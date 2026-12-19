using DocBatchMaster.Core;
using DocBatchMaster.Core.Interfaces;
using DocBatchMaster.Engines.Com;

namespace DocBatchMaster.Engines.Hosting;

/// <summary>
/// 按引擎选择结果把"文档引擎类处理器"的调用路由到对应位数的 EngineHost 进程：
/// Microsoft Word → x64 宿主；WPS Writer → x86 宿主。宿主按需启动、缓存复用，进程死了下次调用自动重启。
///
/// 大批量处理时单个 Word/WPS 自动化实例只能串行跑、且是单线程 CPU 工作（跨进程 COM 往返是主要开销），
/// 因此这里可以开多条并行通道：每条通道是一个独立的 EngineHost 进程 + 独立引擎实例。
/// 通道数默认由本机 CPU 核数自动决定（不需要用户选择），也可以用 DBM_ENGINE_LANES 覆盖；1 即完全退回串行。
/// </summary>
public sealed class EngineHostRouter : IFileParallelism, IDisposable
{
    private readonly object _gate = new();
    private readonly string? _hostDirectoryOverride;
    private readonly Func<EngineProbeResult> _probe;
    private readonly Dictionary<(EngineBitness Bitness, int Slot), EngineHostClient> _clients = new();
    private int _lanes = 1;
    private bool _disposed;
    private bool _wpsRegistrationAttempted;

    public EngineHostRouter(string? hostDirectoryOverride = null, Func<EngineProbeResult>? probe = null)
    {
        _hostDirectoryOverride = hostDirectoryOverride ?? Environment.GetEnvironmentVariable("DBM_ENGINE_HOST_DIR");
        _probe = probe ?? EngineProbe.Detect;
        _lanes = 1;
    }

    public EnginePreference Preference { get; set; } = EnginePreference.Auto;

    /// <summary>
    /// 按本机资源自动决定并行通道数：COM 自动化是 CPU 密集型（每 2 核 1 条），
    /// 同时每个引擎实例要占数百 MB，内存不足时减少通道（每条约预留 1 GB），封顶 4 条。
    /// </summary>
    public static int AutoLanes
    {
        get
        {
            var byCpu = Math.Clamp(Environment.ProcessorCount / 2, 1, 4);
            var availableGb = GC.GetGCMemoryInfo().TotalAvailableMemoryBytes / (1024.0 * 1024 * 1024);
            var byMemory = Math.Clamp((int)(availableGb / 1.0), 1, 4);
            return Math.Min(byCpu, byMemory);
        }
    }

    /// <summary>并行通道数：每条通道是独立的 EngineHost 进程（各自一个 Word/WPS 自动化实例）。</summary>
    public int Lanes
    {
        get => _lanes;
        init => _lanes = Math.Clamp(value, 1, 8);
    }

    /// <summary>供批处理调度器决定同时处理几个文件；应用层自动用 <see cref="AutoLanes"/>，测试默认单通道。</summary>
    public int ParallelFileCount => _lanes;

    public EngineSelection GetSelection() => EngineSelector.Select(_probe(), Preference);

    /// <summary>当前已启动的宿主进程概况（诊断导出用）：位数、通道、PID、是否运行中。不启动任何进程。</summary>
    public IReadOnlyList<string> DescribeRunningHosts()
    {
        var lines = new List<string>();
        lock (_gate)
        {
            foreach (var ((bitness, slot), client) in _clients.OrderBy(pair => pair.Key.Slot))
            {
                var arch = bitness == EngineBitness.X64 ? "x64" : "x86";
                var laneText = _lanes > 1 ? $"通道 {slot + 1}/{_lanes}：" : string.Empty;
                lines.Add(client.IsRunning && client.HostProcessId is { } pid
                    ? $"EngineHost.{arch}：{laneText}运行中（PID {pid}）"
                    : $"EngineHost.{arch}：{laneText}未运行");
            }
        }
        return lines;
    }

    /// <summary>当前各通道实际宿主进程的 PID（只读快照，不启动进程）。压测按这些 PID 采样真实工作负载。</summary>
    public IReadOnlyList<int> RunningHostProcessIds()
    {
        lock (_gate)
        {
            return _clients.Values
                .Select(client => client.IsRunning ? client.HostProcessId : null)
                .Where(pid => pid is not null)
                .Select(pid => pid!.Value)
                .Distinct()
                .ToList();
        }
    }

    /// <summary>一轮采样的结果：各通道引擎状态与代数的快照。</summary>
    public sealed record EngineSnapshot(IReadOnlyList<int> EngineProcessIds, IReadOnlyList<int> Generations);

    /// <summary>一轮采样：被动读取每条已运行通道的引擎 PID 与代数（不启动引擎、不排队任务）。</summary>
    public async Task<EngineSnapshot> SampleEnginesAsync(CancellationToken token = default)
    {
        List<EngineHostClient> clients;
        lock (_gate) clients = _clients.Values.ToList();
        var pids = new List<int>();
        var generations = new List<int>();
        foreach (var client in clients)
        {
            try
            {
                var status = await client.GetEngineStatusAsync(token).ConfigureAwait(false);
                if (status is null) continue;
                generations.Add(status.Generation);
                if (status.ProcessIds is { Length: > 0 } owned) pids.AddRange(owned);
                else if (status.ProcessId > 0) pids.Add(status.ProcessId);
            }
            catch (Exception) { /* 通道刚好启动/退出或超时，忽略这一轮 */ }
        }
        return new EngineSnapshot(pids.Distinct().ToList(), generations);
    }

    /// <summary>各通道引擎当前的 PID（被动读取，不启动引擎、不排队任务）。</summary>
    public async Task<IReadOnlyList<int>> EngineProcessIdsAsync(CancellationToken token = default)
        => (await SampleEnginesAsync(token).ConfigureAwait(false)).EngineProcessIds;

    public bool TryGetUsableEngine(out EngineSelection selection, out string reason)
    {
        selection = GetSelection();

        // WPS 装了却没开“第三方软件兼容”时，普通用户很难自己找到开关：程序替他把当前用户的 COM 注册补上后重新探测。
        // 只在这次实例里尝试一次；写的是 HKCU，不需要管理员权限，也不会覆盖真实 Word 的注册。
        if (!selection.Found)
        {
            var probe = _probe();
            if (probe.WpsInstalledButNotCompatible && !_wpsRegistrationAttempted)
            {
                _wpsRegistrationAttempted = true;
                var registration = WpsCompatibilityRegistrar.EnsureWpsRegistered(probe.WpsExecutablePath);
                if (registration.Changed || registration.Usable)
                    selection = GetSelection();
            }
        }

        if (!selection.Found)
        {
            var probe = _probe();
            reason = probe.WpsInstalledButNotCompatible
                ? "检测到已安装 WPS Writer，但无法为它注册 Word 自动化接口（可能被安全软件拦截）。"
                  + "可尝试在 WPS 中打开「配置工具 → 高级 → 兼容设置」，勾选“WPS Office 兼容第三方系统和软件”，然后重启本程序。"
                : selection.NeedsUserChoice
                    ? "检测到多个文档引擎，请先选择默认引擎（设置里可以改）"
                    : "未找到可用的文档引擎（未安装 Microsoft Word 或 WPS Writer）；OpenXML 步骤仍可使用";
            return false;
        }

        var executable = EngineHostLocator.Find(selection.Bitness, _hostDirectoryOverride);
        if (executable is null)
        {
            var arch = selection.Bitness == EngineBitness.X64 ? "x64" : "x86";
            reason = $"检测到 {selection.Product}，但找不到 {arch} 引擎宿主程序（EngineHost.{arch}.exe）；请重新构建/安装程序";
            return false;
        }

        reason = string.Empty;
        return true;
    }

    public async Task<ProcessResult> ExecuteAsync(
        string processorId, Type optionsType, object options, FileContext context, CancellationToken token = default)
    {
        if (!TryGetUsableEngine(out var selection, out var reason))
            return ProcessResult.Fail(reason);

        var executable = EngineHostLocator.Find(selection.Bitness, _hostDirectoryOverride)!;
        var client = GetClient(selection.Bitness, executable, PickSlotForFile(selection.Bitness, context.OriginalPath));
        return await client.ExecuteAsync(processorId, optionsType, options, context, token).ConfigureAwait(false);
    }

    /// <summary>
    /// 同一个文件的所有步骤固定走同一条通道（按源文件路径做亲和），这样多步骤链的中间产物始终由同一引擎实例处理，
    /// 不同文件之间按轮询分摊到各通道。单通道时恒为 0。
    /// </summary>
    /// <summary>
    /// 同一个文件的所有步骤固定走同一条通道。通道由规范化路径的稳定哈希决定，而不是轮询 + 有上限的缓存：
    /// 缓存被清空时（超过 4096 个文件）原本的映射会丢失，长批次里同一文件可能换到别的通道。
    /// 哈希映射不需要保存任何状态，也保证同一路径在整个 Router 生命周期内总是同一条通道。单通道时恒为 0。
    /// </summary>
    private int PickSlotForFile(EngineBitness bitness, string fileKey)
    {
        if (_lanes <= 1 || string.IsNullOrEmpty(fileKey)) return 0;
        return StableHash(fileKey) % _lanes;
    }

    /// <summary>测试用：查询某个源文件会分配到哪条通道。</summary>
    internal int LaneForFile(string fileKey) => PickSlotForFile(EngineBitness.X64, fileKey);

    /// <summary>FNV-1a 32 位哈希：跨进程、跨运行稳定（string.GetHashCode 每次启动都不同）。</summary>
    private static int StableHash(string value)
    {
        var hash = 2166136261u;
        foreach (var ch in value)
        {
            hash ^= char.ToLowerInvariant(ch);
            hash *= 16777619u;
        }
        return (int)(hash & 0x7FFFFFFF);
    }

    public async Task<EngineHostResponse> GetEngineInfoAsync(EngineBitness bitness, CancellationToken token = default)
    {
        var executable = EngineHostLocator.Find(bitness, _hostDirectoryOverride)
            ?? throw new EngineHostException($"找不到 {bitness} 引擎宿主程序（EngineHost.{(bitness == EngineBitness.X64 ? "x64" : "x86")}.exe）");
        var client = GetClient(bitness, executable, 0);
        return await client.GetEngineInfoAsync(token).ConfigureAwait(false);
    }

    private EngineHostClient GetClient(EngineBitness bitness, string executable, int slot)
    {
        lock (_gate)
        {
            if (_disposed) throw new ObjectDisposedException(nameof(EngineHostRouter));
            var key = (bitness, slot);
            if (!_clients.TryGetValue(key, out var client))
            {
                client = new EngineHostClient(executable);
                _clients[key] = client;
            }
            return client;
        }
    }

    public void Dispose()
    {
        List<EngineHostClient> clients;
        lock (_gate)
        {
            if (_disposed) return;
            _disposed = true;
            clients = _clients.Values.ToList();
            _clients.Clear();
        }
        foreach (var client in clients) client.Dispose();
    }
}
