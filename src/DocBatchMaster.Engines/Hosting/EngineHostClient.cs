using System.Collections.Concurrent;
using System.Diagnostics;
using System.Text;
using System.Text.Json;
using DocBatchMaster.Core;

namespace DocBatchMaster.Engines.Hosting;

/// <summary>引擎宿主进程不可用、崩溃或协议错误。消息可以直接展示给用户。</summary>
public sealed class EngineHostException(string message, Exception? inner = null) : Exception(message, inner);

/// <summary>
/// UI 侧薄客户端：启动指定路径的 EngineHost 进程，用 UTF-8 JSON 行协议通信。
/// 客户端内部按请求 id 配对响应；宿主进程被杀后，正在等待的请求抛出明确异常，
/// 下一次调用会自动重新启动宿主进程。
/// </summary>
public sealed class EngineHostClient : IDisposable
{
    private readonly string _executablePath;
    private readonly object _gate = new();
    private readonly SemaphoreSlim _writeLock = new(1, 1);
    private readonly Dictionary<int, TaskCompletionSource<EngineHostResponse>> _pending = new();
    // 超时后请求可能仍在等待宿主响应；单独记住这些请求，迟到的响应到达时一并移除，避免字典无限增长。
    private readonly HashSet<int> _abandoned = new();
    private readonly ConcurrentQueue<string> _stderrLines = new();
    private Process? _process;
    private StreamWriter? _writer;
    private StreamReader? _reader;
    private Task? _stderrLoop;
    private int _nextId;
    private volatile bool _disposed;
    /// <summary>取消后等待宿主收尾的最长时间：宿主在保存等不可中断阶段时不会无限等。</summary>
    internal static TimeSpan CancelSettleTimeout { get; set; } = TimeSpan.FromSeconds(20);

    public EngineHostClient(string executablePath)
    {
        _executablePath = executablePath;
    }

    public string ExecutablePath => _executablePath;

    /// <summary>请求行已写入宿主管道后触发；测试用它精确制造“请求处理中杀掉宿主”的时序。</summary>
    internal event Action<int>? RequestWritten;

    public int? HostProcessId
    {
        get
        {
            lock (_gate) return _process is { HasExited: false } ? _process.Id : null;
        }
    }

    /// <summary>仍在等待宿主响应的请求数（诊断与测试用）。</summary>
    internal int PendingRequestCount
    {
        get { lock (_gate) return _pending.Count; }
    }

    public bool IsRunning
    {
        get
        {
            lock (_gate) return _process is { HasExited: false };
        }
    }

    private void EnsureProcess()
    {
        lock (_gate)
        {
            if (_disposed) throw new ObjectDisposedException(nameof(EngineHostClient));
            if (_process is { HasExited: false }) return;
            CleanupLocked();
            while (_stderrLines.TryDequeue(out _)) { }   // 新宿主实例的诊断信息重新开始
            if (!File.Exists(_executablePath))
                throw new EngineHostException($"找不到文档引擎宿主程序：{_executablePath}");

            var startInfo = new ProcessStartInfo
            {
                FileName = _executablePath,
                UseShellExecute = false,
                CreateNoWindow = true,
                RedirectStandardInput = true,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
                WorkingDirectory = Path.GetDirectoryName(_executablePath) ?? AppContext.BaseDirectory,
            };
            try
            {
                _process = Process.Start(startInfo) ?? throw new EngineHostException("无法启动文档引擎宿主进程");
            }
            catch (Exception ex) when (ex is not EngineHostException)
            {
                throw new EngineHostException($"无法启动文档引擎宿主程序：{_executablePath}（{ex.Message}）", ex);
            }

            _writer = new StreamWriter(_process.StandardInput.BaseStream, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false))
            {
                AutoFlush = true,
                NewLine = "\n",
            };
            _reader = new StreamReader(_process.StandardOutput.BaseStream, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false));
            var process = _process;
            var reader = _reader;
            _ = Task.Run(() => ReadLoopAsync(process, reader));
            _stderrLoop = Task.Run(() => ReadErrorLoopAsync(process));
        }
    }

    public async Task<ProcessResult> ExecuteAsync(
        string processorId, Type optionsType, object options, FileContext context, CancellationToken token = default)
    {
        token.ThrowIfCancellationRequested();
        var requestId = Interlocked.Increment(ref _nextId);
        var optionsElement = JsonSerializer.SerializeToElement(options, optionsType, EngineHostJson.Options);
        var request = new EngineHostRequest
        {
            Id = requestId,
            Op = "execute",
            Processor = processorId,
            Options = optionsElement,
            File = context.WorkingPath,
            OriginalPath = context.OriginalPath,
            OutputDirectory = context.OutputDirectory,
        };

        var tcs = new TaskCompletionSource<EngineHostResponse>(TaskCreationOptions.RunContinuationsAsynchronously);
        EnsureProcess();
        lock (_gate) _pending[requestId] = tcs;

        try
        {
            await WriteLineAsync(EngineHostJson.Serialize(request)).ConfigureAwait(false);
            RequestWritten?.Invoke(requestId);
        }
        catch
        {
            lock (_gate) _pending.Remove(requestId);
            throw;
        }

        // 请求行写出去之后再注册取消：保证 cancel 消息一定排在对应的 execute 消息后面
        using var registration = token.Register(() =>
        {
            _ = SendCancelAsync(requestId);
            // 不立刻宣告取消：等宿主确认（cancelled / result / error / 宿主退出）后再定稿，
            // 否则界面会显示“已取消”而宿主仍可能在保存文件。超时后仍按取消返回，不无限等待。
            _ = SettleAfterCancelAsync(requestId, tcs, token);
        });

        EngineHostResponse response;
        try
        {
            response = await tcs.Task.ConfigureAwait(false);
        }
        catch (OperationCanceledException)
        {
            RemovePending(requestId);
            throw new OperationCanceledException("操作已取消", token);
        }

        return response.Type switch
        {
            "result" => new ProcessResult
            {
                IsSuccess = response.Ok,
                IsSkipped = response.Skipped,
                Message = response.Message ?? string.Empty,
                OutputFilePath = response.OutputFilePath,
            },
            "cancelled" => throw new OperationCanceledException(response.Message ?? "操作已取消", token),
            "error" => throw new EngineHostException(response.Error ?? response.Message ?? "文档引擎宿主处理失败"),
            _ => throw new EngineHostException($"文档引擎宿主返回了未知消息类型：{response.Type}"),
        };
    }

    private async Task SettleAfterCancelAsync(
        int requestId, TaskCompletionSource<EngineHostResponse> tcs, CancellationToken token)
    {
        var timeout = Task.Delay(CancelSettleTimeout, CancellationToken.None);
        var completed = await Task.WhenAny(tcs.Task, timeout).ConfigureAwait(false);
        if (completed == timeout)
        {
            // 宿主在超时内没有确认：按取消返回，不无限等待。
            lock (_gate)
            {
                if (_pending.ContainsKey(requestId)) _abandoned.Add(requestId);
                _pending.Remove(requestId);
            }
            tcs.TrySetCanceled(token);
        }
        // 宿主先返回时不再改写结果：cancelled/result/error 都交给正常响应路径，保持一致。
    }

    private void RemovePending(int requestId)
    {
        lock (_gate)
        {
            _pending.Remove(requestId);
            _abandoned.Remove(requestId);
        }
    }

    /// <summary>
    /// 被动查询当前引擎状态：宿主只读内存里的状态，不会启动 Word/WPS，也不会排队执行任何任务。
    /// 宿主未运行时返回 null（不启动宿主）。
    /// </summary>
    public async Task<EngineHostResponse?> GetEngineStatusAsync(CancellationToken token = default)
    {
        Process? process;
        lock (_gate) process = _process;
        if (process is not { HasExited: false }) return null;

        var requestId = Interlocked.Increment(ref _nextId);
        var request = new EngineHostRequest { Id = requestId, Op = "engine_status" };
        var tcs = new TaskCompletionSource<EngineHostResponse>(TaskCreationOptions.RunContinuationsAsynchronously);
        lock (_gate) _pending[requestId] = tcs;

        try
        {
            await WriteLineAsync(EngineHostJson.Serialize(request)).ConfigureAwait(false);
        }
        catch
        {
            lock (_gate) _pending.Remove(requestId);
            return null;
        }

        using var registration = token.Register(() => tcs.TrySetCanceled(token));
        // 被动查询必须有超时：宿主还活着但管道不返回时，采样不能被永久卡住。
        var timeout = Task.Delay(TimeSpan.FromSeconds(5), CancellationToken.None);
        try
        {
            var completed = await Task.WhenAny(tcs.Task, timeout).ConfigureAwait(false);
            if (completed == timeout)
            {
                RemovePending(requestId);
                return null;
            }
            return await tcs.Task.ConfigureAwait(false);
        }
        catch (OperationCanceledException)
        {
            RemovePending(requestId);
            throw;
        }
    }

    public async Task<EngineHostResponse> GetEngineInfoAsync(CancellationToken token = default)
    {
        var requestId = Interlocked.Increment(ref _nextId);
        var request = new EngineHostRequest { Id = requestId, Op = "engine_info" };
        var tcs = new TaskCompletionSource<EngineHostResponse>(TaskCreationOptions.RunContinuationsAsynchronously);
        EnsureProcess();
        lock (_gate) _pending[requestId] = tcs;

        try
        {
            await WriteLineAsync(EngineHostJson.Serialize(request)).ConfigureAwait(false);
        }
        catch
        {
            lock (_gate) _pending.Remove(requestId);
            throw;
        }

        using var registration = token.Register(() => tcs.TrySetCanceled(token));
        EngineHostResponse response;
        try
        {
            response = await tcs.Task.ConfigureAwait(false);
        }
        catch (OperationCanceledException)
        {
            // 宿主可能一直不响应：取消后主动移除等待项，不让它滞留在字典里。
            RemovePending(requestId);
            throw;
        }
        return response.Type switch
        {
            "engine_info" => response,
            "error" => throw new EngineHostException(response.Error ?? response.Message ?? "获取引擎信息失败"),
            _ => throw new EngineHostException($"文档引擎宿主返回了未知消息类型：{response.Type}"),
        };
    }

    private async Task WriteLineAsync(string line)
    {
        await _writeLock.WaitAsync().ConfigureAwait(false);
        try
        {
            StreamWriter? writer;
            lock (_gate) writer = _writer;
            if (writer is null)
                throw new EngineHostException("文档引擎宿主进程未运行或已退出；下一个任务会重新启动宿主。");

            try
            {
                await writer.WriteLineAsync(line).ConfigureAwait(false);
                await writer.FlushAsync().ConfigureAwait(false);
            }
            catch (Exception ex) when (ex is IOException or ObjectDisposedException)
            {
                throw new EngineHostException("无法写入文档引擎宿主进程（进程可能已退出）；下一个任务会重新启动宿主。", ex);
            }
        }
        finally
        {
            _writeLock.Release();
        }
    }

    private async Task SendCancelAsync(int targetId)
    {
        if (_disposed) return;
        try
        {
            var cancel = new EngineHostRequest
            {
                Id = Interlocked.Increment(ref _nextId),
                Op = "cancel",
                TargetId = targetId,
            };
            await WriteLineAsync(EngineHostJson.Serialize(cancel)).ConfigureAwait(false);
        }
        catch
        {
            // 宿主已经退出时取消自然也没有意义
        }
    }

    private async Task ReadLoopAsync(Process process, StreamReader reader)
    {
        try
        {
            string? line;
            while ((line = await reader.ReadLineAsync().ConfigureAwait(false)) is not null)
            {
                EngineHostResponse? response;
                try { response = EngineHostJson.Deserialize<EngineHostResponse>(line); }
                catch (JsonException) { continue; }
                if (response is null) continue;
                if (response.Type == "progress") continue;

                TaskCompletionSource<EngineHostResponse>? waiter = null;
                lock (_gate)
                {
                    if (_pending.TryGetValue(response.Id, out var found))
                    {
                        _pending.Remove(response.Id);
                        _abandoned.Remove(response.Id);
                        waiter = found;
                    }
                    else
                    {
                        // 超时后已被放弃的请求：迟到的响应直接丢弃，已无等待者。
                        _abandoned.Remove(response.Id);
                    }
                }
                waiter?.TrySetResult(response);
            }
        }
        catch (Exception)
        {
            // 管道关闭等，下面统一按宿主退出处理
        }

        int? exitCode = null;
        try
        {
            if (process.HasExited) exitCode = process.ExitCode;
        }
        catch (InvalidOperationException) { /* 进程对象已经释放 */ }

        var stderr = string.Join(" | ", _stderrLines.TakeLast(3));
        var reason = $"文档引擎宿主进程已退出{(exitCode is null ? string.Empty : $"（退出码 {exitCode}）")}"
            + (string.IsNullOrWhiteSpace(stderr) ? "；下一个任务会重新启动宿主。" : $"：{stderr}；下一个任务会重新启动宿主。");

        lock (_gate)
        {
            if (!ReferenceEquals(_process, process)) return;    // 已经换成新的宿主进程了
            CleanupLocked();
            FailPendingLocked(reason);
        }
    }

    private async Task ReadErrorLoopAsync(Process process)
    {
        try
        {
            var reader = process.StandardError;
            string? line;
            while ((line = await reader.ReadLineAsync().ConfigureAwait(false)) is not null)
            {
                _stderrLines.Enqueue(line);
                while (_stderrLines.Count > 50) _stderrLines.TryDequeue(out _);
            }
        }
        catch (Exception)
        {
            // 进程退出时管道关闭
        }
    }

    private void FailPendingLocked(string reason)
    {
        var pending = _pending.Values.ToList();
        _pending.Clear();
        foreach (var waiter in pending) waiter.TrySetException(new EngineHostException(reason));
    }

    private void CleanupLocked()
    {
        try { _writer?.Dispose(); }
        catch (Exception) { /* 管道已关闭 */ }
        try { _reader?.Dispose(); }
        catch (Exception) { /* 管道已关闭 */ }
        try
        {
            if (_process is not null)
            {
                if (!_process.HasExited) _process.Kill();
                _process.Dispose();
            }
        }
        catch (Exception) { /* 进程已退出或已释放 */ }
        _writer = null;
        _reader = null;
        _process = null;
    }

    public void Dispose()
    {
        Process? process;
        lock (_gate)
        {
            if (_disposed) return;
            _disposed = true;
            process = _process;
        }

        if (process is { HasExited: false })
        {
            var lockAcquired = false;
            try
            {
                var shutdown = EngineHostJson.Serialize(new EngineHostRequest
                {
                    Id = Interlocked.Increment(ref _nextId),
                    Op = "shutdown",
                });
                lockAcquired = _writeLock.Wait(300);
                try
                {
                    if (lockAcquired)
                    {
                        _writer?.WriteLine(shutdown);
                        _writer?.Flush();
                    }
                }
                finally
                {
                    if (lockAcquired)
                    {
                        try { _writeLock.Release(); }
                        catch (ObjectDisposedException) { /* 已释放 */ }
                    }
                }
                if (!process.WaitForExit(1500)) process.Kill();
            }
            catch (Exception)
            {
                try { if (!process.HasExited) process.Kill(); }
                catch (Exception) { /* 进程已退出 */ }
            }
        }

        lock (_gate)
        {
            CleanupLocked();
            FailPendingLocked("文档引擎宿主已关闭");
        }
        _writeLock.Dispose();
        _ = _stderrLoop;
    }
}
