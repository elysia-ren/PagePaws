using System.Collections.Concurrent;
using System.ComponentModel;
using System.Diagnostics;
using System.Management;
using System.Runtime.InteropServices;

namespace DocBatchMaster.Engines.Com;

/// <summary>文档引擎（WPS Writer / Microsoft Word）整体不可用，不是某个文档导致的。Message 可以直接展示给用户。</summary>
public sealed class EngineUnavailableException(string message, Exception? inner = null) : Exception(message, inner);

/// <summary>当前正在工作的引擎。</summary>
public sealed record EngineInfo(string Product, string Version, int ProcessId);

/// <summary>
/// 引擎实例的句柄。COM 类型只存在于本程序集内部，不对外暴露——
/// 一是界面层不该碰 COM，二是嵌入的互操作类型不允许出现在对外的泛型签名里（编译器会报 CS1769）。
/// </summary>
public sealed class EngineHandle
{
    internal EngineHandle(Word.Application app) => App = app;

    internal Word.Application App { get; }
}

/// <summary>
/// 文档引擎宿主。所有 COM 调用都在它自己的一条 STA 线程上串行执行。
///
/// 它保证四件事：
///   1. 引擎在第一次使用时才启动，不是程序一启动就启动；
///   2. 启动失败、崩溃、卡死都以异常回传给调用方，界面不会一直等下去；
///   3. 引擎进程崩溃后，下一个任务会自动重新启动引擎；
///   4. 只结束"我们通过 COM 激活出来的"那个引擎进程，绝不会动用户自己打开的 WPS / Word 窗口。
/// </summary>
public sealed class WordComHost : IDisposable
{
    private static readonly string[] EngineProcessNames = { "WINWORD", "wps" };
    private static readonly TimeSpan CancelGrace = TimeSpan.FromSeconds(3);
    private static readonly TimeSpan ExitGrace = TimeSpan.FromSeconds(3);

    private readonly BlockingCollection<WorkItem> _queue = new();
    private readonly object _gate = new();
    private readonly Func<EngineHandle> _activator;
    private readonly TimeSpan _operationTimeout;
    private Thread? _worker;
    private List<OwnedProcess> _owned = new();
    private readonly object _ownedGate = new();
    private int _operationsOnEngine;
    private Exception? _fatal;
    private volatile bool _disposed;

    private EngineInfo? _engine;

    /// <summary>当前引擎信息；引擎尚未启动时为 null。跨线程读取用 Volatile 保证可见性。</summary>
    public EngineInfo? Engine
    {
        get => Volatile.Read(ref _engine);
        private set => Volatile.Write(ref _engine, value);
    }

    /// <summary>引擎实例代数：每次启动或回收都会递增。并行采样用它判断某条通道是否发生过重启。</summary>
    public int EngineGeneration => Volatile.Read(ref _engineGeneration);

    /// <summary>正在运行（已启动且未回收）的引擎实例代数；引擎未运行时为 0。用于区分“首次启动”与“重启”。</summary>
    public int RunningEngineGeneration => Engine is null ? 0 : Volatile.Read(ref _engineGeneration);

    private int _engineGeneration;

    /// <summary>可选的日志回调，用于记录不影响使用但值得知道的情况。</summary>
    public Action<string>? Log { get; set; }

    /// <summary>
    /// 单个引擎实例最多连续处理多少个请求后主动重启（0 = 不限制）。
    /// Word 在连续自动化中会持续累积句柄/内存，EngineHost 设成 200 让占用有上界；
    /// 重启只是下一个请求重新启动引擎，对调用方透明。
    /// </summary>
    public int RecycleAfterOperations { get; set; }

    /// <summary>当前宿主认领的引擎进程 PID（命令行带 /Automation 的那些）。</summary>
    public IReadOnlyList<int> OwnedProcessIds
    {
        get
        {
            try { lock (_ownedGate) return _owned.Select(p => p.Id).ToList(); }
            catch (Exception) { return Array.Empty<int>(); }
        }
    }

    /// <param name="operationTimeout">单个操作最长允许占用引擎的时间，超过就结束引擎进程（防止个别文档把引擎卡死）。</param>
    /// <param name="activator">创建引擎实例的方式。测试里可以换成一个会抛异常的工厂。</param>
    public WordComHost(TimeSpan? operationTimeout = null, Func<EngineHandle>? activator = null)
    {
        _operationTimeout = operationTimeout ?? TimeSpan.FromMinutes(3);
        _activator = activator ?? (static () => new EngineHandle(new Word.Application()));
    }

    /// <summary>在引擎的专用线程上执行一段操作。</summary>
    public Task<T> RunAsync<T>(Func<EngineHandle, CancellationToken, T> action, CancellationToken token = default)
    {
        var tcs = new TaskCompletionSource<T>(TaskCreationOptions.RunContinuationsAsynchronously);

        void Invoke(Word.Application app)
        {
            if (token.IsCancellationRequested)
            {
                tcs.TrySetCanceled(token);
                return;
            }
            try { tcs.TrySetResult(action(new EngineHandle(app), token)); }
            catch (Exception ex)
            {
                tcs.TrySetException(ex);
                throw;      // 让宿主线程知道这次操作把引擎弄坏了没有（例如引擎进程崩溃 / RPC 断开）
            }
        }

        var item = new WorkItem(Invoke, ex => tcs.TrySetException(ex), () => tcs.TrySetCanceled(token), token);
        lock (_gate)
        {
            if (_disposed)
            {
                item.Fail(new ObjectDisposedException(nameof(WordComHost)));
                return tcs.Task;
            }
            try
            {
                _queue.Add(item);
                if (_worker == null)
                {
                    _worker = new Thread(StaLoop) { IsBackground = true, Name = "DocEngineStaWorker" };
                    _worker.SetApartmentState(ApartmentState.STA);
                    _worker.Start();
                }
            }
            catch (Exception ex) when (ex is InvalidOperationException or ObjectDisposedException)
            {
                item.Fail(new ObjectDisposedException(nameof(WordComHost)));
            }
        }
        return tcs.Task;
    }

    /// <summary>确保引擎已经启动，并返回引擎信息。引擎起不来时以 <see cref="EngineUnavailableException"/> 返回，不会挂起。</summary>
    public Task<EngineInfo> GetEngineInfoAsync(CancellationToken token = default)
        => RunAsync((_, _) => Engine ?? throw new InvalidOperationException("引擎尚未就绪"), token);

    /// <summary>
    /// 被动查询：只返回当前已存在的引擎信息，绝不启动引擎、也不往工作队列里排任何任务。
    /// 诊断与压力测试采样用它，避免“为了观察状态反而启动了引擎”。
    /// </summary>
    public EngineInfo? TryGetEngineInfo()
    {
        try
        {
            if (_worker is null || _disposed) return null;
            return Engine;
        }
        catch (Exception)
        {
            return null;
        }
    }

    private sealed record WorkItem(
        Action<Word.Application> Invoke,
        Action<Exception> Fail,
        Action Cancel,
        CancellationToken Token);

    private void StaLoop()
    {
        Word.Application? app = null;
        try
        {
            foreach (var item in _queue.GetConsumingEnumerable())
            {
                if (_disposed)
                {
                    item.Fail(new OperationCanceledException("程序正在关闭，操作未执行"));
                    continue;
                }
                if (item.Token.IsCancellationRequested)
                {
                    item.Cancel();
                    continue;
                }

                try
                {
                    if (app == null) (app, _owned) = StartEngine();
                    RunWithWatchdog(item, app, _owned);
                    // WPS 在关闭最后一个文档后会退出自己的进程，不抛异常；
                    // 每做完一件事都查一下引擎还在不在，不在了就清掉，下一个任务重新启动。
                    if (app != null && _owned.Any(p => p.HasExited))
                    {
                        ShutdownEngine(app, _owned);
                        app = null;
                    }
                }
                catch (Exception ex)
                {
                    item.Fail(ex);
                    if (app != null && IsEngineBroken(ex, _owned))
                    {
                        // 引擎进程崩溃、被看门狗结束，或者 RPC 连接已经断开：
                        // 立刻清掉这个已经不可用的引擎实例，下一个任务到来时重新启动。
                        ShutdownEngine(app, _owned);
                        app = null;
                    }
                }

                if (app != null && RecycleAfterOperations > 0)
                {
                    _operationsOnEngine++;
                    if (_operationsOnEngine >= RecycleAfterOperations)
                    {
                        Log?.Invoke($"引擎实例已处理 {_operationsOnEngine} 个请求，主动重启以回收内存与句柄。");
                        ShutdownEngine(app, _owned);
                        app = null;
                    }
                }
            }
        }
        catch (Exception ex)
        {
            _fatal = ex;    // 队列自身出了故障，极少见
        }
        finally
        {
            ShutdownEngine(app, _owned);
            while (_queue.TryTake(out var leftover))                    // 绝不让排队的任务没有结果
                leftover.Fail(_fatal ?? new EngineUnavailableException("文档引擎已关闭"));
        }
    }

    /// <summary>给一次操作加看门狗：超时，或者用户取消后 3 秒还没返回，就结束引擎进程。</summary>
    private void RunWithWatchdog(WorkItem item, Word.Application app, IReadOnlyList<OwnedProcess> owned)
    {
        var finished = 0;
        using var watchdog = new Timer(_ =>
        {
            if (Interlocked.Exchange(ref finished, 1) == 0) { lock (_ownedGate) { if (owned.Count > 0) KillAll(owned); } }
        }, null, _operationTimeout, Timeout.InfiniteTimeSpan);

        using var onCancel = item.Token.Register(() =>
        {
            try { watchdog.Change(CancelGrace, Timeout.InfiniteTimeSpan); }
            catch (ObjectDisposedException) { /* 操作已经做完了 */ }
        });

        try { item.Invoke(app); }
        finally { Interlocked.Exchange(ref finished, 1); }
    }

    private (Word.Application App, List<OwnedProcess> Owned) StartEngine()
    {
        // 多通道并行时多个 EngineHost 会同时激活引擎：若不加跨进程互斥，A 宿主可能把 B 刚起的 /Automation
        // 进程也认领进自己的所有权列表，退出时互相误杀。用一个命名互斥体把“激活→认领完成”串行化，
        // 认领之后才放行另一个宿主，保证每个宿主只认领自己新唤起的那批进程。
        using var activationGate = new Mutex(false, @"Local\PagePaws.EngineActivation");
        var gateTaken = false;
        try
        {
            try { gateTaken = activationGate.WaitOne(TimeSpan.FromSeconds(90)); }
            catch (AbandonedMutexException) { gateTaken = true; }
            if (!gateTaken)
                throw new EngineUnavailableException("等待引擎激活超时（另一个引擎实例启动过慢），请稍后重试");
            return StartEngineWithinGate();
        }
        finally
        {
            if (gateTaken)
            {
                try { activationGate.ReleaseMutex(); } catch (ApplicationException) { /* 不是持有线程 */ }
            }
        }
    }

    private (Word.Application App, List<OwnedProcess> Owned) StartEngineWithinGate()
    {
        var before = CurrentEnginePids();
        var activatedAtUtc = DateTime.UtcNow;
        _operationsOnEngine = 0;

        Word.Application app;
        try
        {
            app = _activator().App;
        }
        catch (COMException ex)
        {
            throw new EngineUnavailableException(DescribeActivationFailure(ex), ex);
        }

        // 先确认这次激活确实创建了我们自己的新 /Automation 进程，再做任何会修改
        // 可见性/选项的操作。若无法确认（COM 可能复用了用户已打开的实例，或 WMI 不可用），
        // 宁可让本次操作失败，也绝不隐藏或关闭用户正在使用的 Word/WPS。
        var owned = FindOwnedProcesses(before, activatedAtUtc);
        if (owned.Count == 0)
        {
            try { Marshal.FinalReleaseComObject(app); }
            catch (Exception) { /* 已经释放或进程已退出 */ }
            throw new EngineUnavailableException(
                "无法确认文档引擎进程所有权：这次激活没有产生新的 /Automation 引擎进程" +
                "（可能复用了已打开的用户实例，或系统 WMI 不可用）。" +
                "为避免隐藏或关闭你正在使用的 Word/WPS，本次未处理；请关闭已打开的 Word/WPS 后重试。");
        }

        try
        {
            app.Visible = false;
            app.DisplayAlerts = Word.WdAlertLevel.wdAlertsNone;     // 禁止一切弹窗阻塞后台线程
            app.ScreenUpdating = false;
        }
        catch (COMException ex)
        {
            try { Marshal.FinalReleaseComObject(app); }
            catch (Exception) { /* 已经释放 */ }
            try { KillAll(owned); }
            catch (Exception) { /* 清理尽力而为 */ }
            foreach (var process in owned) process.Dispose();
            lock (_ownedGate) _owned = new();
            throw new EngineUnavailableException($"无法初始化文档引擎：{ex.Message}", ex);
        }

        // 禁止文档里的宏在后台运行。个别引擎不支持这个设置时跳过并记日志。
        try { app.AutomationSecurity = Office.MsoAutomationSecurity.msoAutomationSecurityForceDisable; }
        catch (COMException ex) { Log?.Invoke($"无法设置 AutomationSecurity，建议检查引擎的宏安全设置：{ex.Message}"); }

        var product = owned.Any(p => p.IsWps) ? "WPS Writer" : "Microsoft Word";
        var version = "未知版本";
        try { version = app.Version; }
        catch (COMException) { /* 读不到版本不影响使用 */ }

        Engine = new EngineInfo(product, version, owned[0].Id);
        Interlocked.Increment(ref _engineGeneration);

        // WPS 有关闭最后一个文档就退出的行为：留一个隐藏的空文档占位，批次里才能连续处理多个文件。
        // 这个文档只在 Exit 时由 Quit 一起丢弃（不保存）。
        if (product == "WPS Writer")
        {
            try { app.Documents.Add(); }
            catch (COMException ex) { Log?.Invoke($"无法创建 WPS 占位文档：{ex.Message}"); }
        }
        return (app, owned);
    }

    private void ShutdownEngine(Word.Application? app, IReadOnlyList<OwnedProcess> owned)
    {
        if (Engine is not null) Interlocked.Increment(ref _engineGeneration);
        Engine = null;
        _operationsOnEngine = 0;
        if (app != null && owned.Count > 0)
        {
            try { app.Quit(Word.WdSaveOptions.wdDoNotSaveChanges); }
            catch (Exception) { /* 引擎已经不在了 */ }
        }
        lock (_ownedGate) _owned.RemoveAll(p => owned.Contains(p));
        if (app != null)
        {
            try { Marshal.FinalReleaseComObject(app); }
            catch (Exception) { /* 已经释放过，或者引擎已经死了 */ }
        }

        // 给引擎 3 秒正常退出；没退出的只可能是我们自己那个 /Automation 实例，结束它
        var deadline = DateTime.UtcNow + ExitGrace;
        foreach (var process in owned)
        {
            var left = deadline - DateTime.UtcNow;
            try
            {
                if (left > TimeSpan.Zero) process.WaitForExit(left);
            }
            catch (Exception) { /* 进程已经退出 */ }
        }
        KillAll(owned);
        foreach (var process in owned) process.Dispose();
        lock (_ownedGate) _owned = new();
    }

    private static void KillAll(IReadOnlyList<OwnedProcess> owned)
    {
        foreach (var process in owned) process.Kill();
    }

    /// <summary>
    /// 这次操作的异常是否说明整个引擎已经不可用了。
    /// 单个文档打不开（密码错误、文件损坏）不算——那些只影响当前文件，引擎还能继续用。
    /// </summary>
    private static bool IsEngineBroken(Exception ex, IReadOnlyList<OwnedProcess> owned)
    {
        if (owned.Any(p => p.HasExited)) return true;
        if (ex is InvalidComObjectException) return true;
        if (IsDisconnectHResult(ex.HResult)) return true;
        if (ex.InnerException is { } inner && ReferenceEquals(inner, ex) == false && IsEngineBroken(inner, owned))
            return true;
        return ex.Message.Contains("0x800706BA", StringComparison.OrdinalIgnoreCase)
            || ex.Message.Contains("0x800706BE", StringComparison.OrdinalIgnoreCase)
            || ex.Message.Contains("0x800706BF", StringComparison.OrdinalIgnoreCase)
            || ex.Message.Contains("0x80010108", StringComparison.OrdinalIgnoreCase);
    }

    private static bool IsDisconnectHResult(int hresult)
    {
        return hresult is unchecked((int)0x800706BA)    // RPC_S_SERVER_UNAVAILABLE
            or unchecked((int)0x800706BE)               // RPC_S_CALL_FAILED
            or unchecked((int)0x800706BF)               // RPC_S_CALL_FAILED_DNE
            or unchecked((int)0x80010108)               // RPC_E_DISCONNECTED
            or unchecked((int)0x800401FD)               // CO_E_OBJECTNOTCONNECTED
            or unchecked((int)0x80080005);              // CO_E_SERVER_EXEC_FAILURE
    }

    private static HashSet<int> CurrentEnginePids()
    {
        var ids = new HashSet<int>();
        foreach (var name in EngineProcessNames)
        {
            foreach (var process in Process.GetProcessesByName(name))
            {
                ids.Add(process.Id);
                process.Dispose();
            }
        }
        return ids;
    }

    /// <summary>
    /// 找引擎激活之后新出现的引擎进程，只认命令行带 /Automation 的进程；
    /// WMI 不可用、拿不到命令行或命令行不含 automation 时返回空列表，由上层拒绝启动。
    /// 启动时间也参与判断，防止 PID 复用或认领已有进程。留最多 4 秒余量。
    /// 一次激活可能新增不止一个进程（WPS 就会同时起两个），全部认领、退出时一并清理。
    /// </summary>
    private static List<OwnedProcess> FindOwnedProcesses(HashSet<int> before, DateTime activatedAtUtc)
    {
        var found = new List<OwnedProcess>();
        var seen = new HashSet<int>(before);
        for (var attempt = 0; attempt < 40; attempt++)
        {
            foreach (var name in EngineProcessNames)
            {
                foreach (var process in Process.GetProcessesByName(name))
                {
                    if (seen.Contains(process.Id))
                    {
                        process.Dispose();
                        continue;
                    }
                    var owned = OwnedProcess.TryCreate(process, activatedAtUtc);      // 接手 process 的释放
                    if (owned != null)
                    {
                        found.Add(owned);
                        seen.Add(process.Id);
                    }
                    else
                    {
                        process.Dispose();
                    }
                }
            }
            if (found.Count > 0 && attempt >= 2) break;      // 找到之后再扫一小会儿，收齐同一批启动的进程
            Thread.Sleep(100);
        }
        return found;
    }

    private static string DescribeActivationFailure(COMException ex)
    {
        const int ClassNotRegistered = unchecked((int)0x80040154);
        if (ex.HResult == ClassNotRegistered)
        {
            // 注册表分 32 位和 64 位两个视图，进程只能看到自己那一个
            return IntPtr.Size == 8
                ? "64 位进程找不到文档引擎的 COM 注册。这台机器上的引擎可能只注册在 32 位视图里，按用户安装的 WPS 就是这样。"
                : "32 位进程找不到文档引擎的 COM 注册。请确认已安装 WPS Writer 或 Microsoft Word。";
        }
        return "无法启动文档引擎。请确认已安装 WPS Writer 或 Microsoft Word；WPS 还需要在「配置工具 → 高级 → 兼容设置」里启用第三方软件兼容。";
    }

    public void Dispose()
    {
        Thread? worker;
        lock (_gate)
        {
            if (_disposed) return;
            _disposed = true;
            try { _queue.CompleteAdding(); }
            catch (ObjectDisposedException) { /* 已经释放 */ }
            worker = _worker;
            if (worker == null)
            {
                _queue.Dispose();     // 从没用过引擎，没有线程要收
                return;
            }
        }

        // 正常关闭在 3 秒内完成。万一还卡着，直接结束引擎进程，保证关掉窗口后不留残留。
        if (!worker.Join(ExitGrace + TimeSpan.FromSeconds(2)))
        {
            List<OwnedProcess> owned;
            lock (_ownedGate) owned = _owned.ToList();
            KillAll(owned);
        }
    }

    /// <summary>我们通过 COM 激活出来的引擎进程。</summary>
    private sealed class OwnedProcess : IDisposable
    {
        private readonly Process _process;
        public int Id { get; }
        public bool IsWps { get; }
        private DateTime StartTimeUtc { get; }

        private OwnedProcess(Process process, DateTime startTimeUtc)
        {
            _process = process;
            Id = process.Id;
            IsWps = process.ProcessName.Equals("wps", StringComparison.OrdinalIgnoreCase);
            StartTimeUtc = startTimeUtc;
        }

        public bool HasExited
        {
            get { try { return _process.HasExited; } catch { return true; } }
        }

        /// <summary>
        /// 只认命令行里带 automation 的新进程：那是 COM 替我们启动的实例。
        /// WMI 不可用、拿不到命令行、启动时间对不上或命令行没有 automation 时一律返回 null，
        /// 由上层拒绝启动引擎；宁可失败，也不臆测进程所有权去隐藏/关闭用户已有的窗口。
        /// </summary>
        public static OwnedProcess? TryCreate(Process process, DateTime activatedAtUtc)
        {
            try
            {
                var startTimeUtc = process.StartTime.ToUniversalTime();
                if (startTimeUtc < activatedAtUtc.AddSeconds(-2)) return null;      // 激活之前就存在的进程不是我们启动的
                try
                {
                    using var searcher = new ManagementObjectSearcher($"SELECT CommandLine FROM Win32_Process WHERE ProcessId = {process.Id}");
                    using var rows = searcher.Get();
                    foreach (ManagementObject row in rows)
                    {
                        using (row)
                        {
                            if (Convert.ToString(row["CommandLine"]) is { } commandLine
                                && commandLine.Contains("automation", StringComparison.OrdinalIgnoreCase))
                            {
                                return new OwnedProcess(process, startTimeUtc);
                            }
                        }
                    }
                }
                catch (Exception ex) when (ex is ManagementException or InvalidOperationException or Win32Exception)
                {
                    // WMI 不可用：无法证明进程归属，不认领
                    return null;
                }
                return null;
            }
            catch (Exception ex) when (ex is ManagementException or InvalidOperationException or Win32Exception or NotSupportedException)
            {
                return null;
            }
        }

        public bool WaitForExit(TimeSpan timeout)
        {
            try { return _process.WaitForExit(timeout); }
            catch (Win32Exception) { return true; }
        }

        /// <summary>结束前再核对一次启动时间：PID 已经被别的进程复用时什么都不做。</summary>
        public void Kill()
        {
            try
            {
                if (_process.HasExited) return;
                if (_process.StartTime.ToUniversalTime() != StartTimeUtc) return;
                _process.Kill();
            }
            catch (Win32Exception) { /* 进程已经退出 */ }
            catch (InvalidOperationException) { /* 进程已经退出 */ }
        }

        public void Dispose() => _process.Dispose();
    }
}
