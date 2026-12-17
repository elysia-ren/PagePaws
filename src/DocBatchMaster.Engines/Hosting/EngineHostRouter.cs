using DocBatchMaster.Core;
using DocBatchMaster.Engines.Com;

namespace DocBatchMaster.Engines.Hosting;

/// <summary>
/// 按引擎选择结果把"文档引擎类处理器"的调用路由到对应位数的 EngineHost 进程：
/// Microsoft Word → x64 宿主；WPS Writer → x86 宿主。宿主按需启动、缓存复用，进程死了下次调用自动重启。
/// </summary>
public sealed class EngineHostRouter : IDisposable
{
    private readonly object _gate = new();
    private readonly string? _hostDirectoryOverride;
    private readonly Func<EngineProbeResult> _probe;
    private readonly Dictionary<EngineBitness, EngineHostClient> _clients = new();
    private bool _disposed;

    public EngineHostRouter(string? hostDirectoryOverride = null, Func<EngineProbeResult>? probe = null)
    {
        _hostDirectoryOverride = hostDirectoryOverride ?? Environment.GetEnvironmentVariable("DBM_ENGINE_HOST_DIR");
        _probe = probe ?? EngineProbe.Detect;
    }

    public EnginePreference Preference { get; set; } = EnginePreference.Auto;

    public EngineSelection GetSelection() => EngineSelector.Select(_probe(), Preference);

    /// <summary>当前已启动的宿主进程概况（诊断导出用）：位数、PID、是否运行中。不启动任何进程。</summary>
    public IReadOnlyList<string> DescribeRunningHosts()
    {
        var lines = new List<string>();
        lock (_gate)
        {
            foreach (var (bitness, client) in _clients)
            {
                var arch = bitness == EngineBitness.X64 ? "x64" : "x86";
                lines.Add(client.IsRunning && client.HostProcessId is { } pid
                    ? $"EngineHost.{arch}：运行中（PID {pid}）"
                    : $"EngineHost.{arch}：未运行");
            }
        }
        return lines;
    }

    public bool TryGetUsableEngine(out EngineSelection selection, out string reason)
    {
        selection = GetSelection();
        if (!selection.Found)
        {
            reason = selection.NeedsUserChoice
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
        var client = GetClient(selection.Bitness, executable);
        return await client.ExecuteAsync(processorId, optionsType, options, context, token).ConfigureAwait(false);
    }

    public async Task<EngineHostResponse> GetEngineInfoAsync(EngineBitness bitness, CancellationToken token = default)
    {
        var executable = EngineHostLocator.Find(bitness, _hostDirectoryOverride)
            ?? throw new EngineHostException($"找不到 {bitness} 引擎宿主程序（EngineHost.{(bitness == EngineBitness.X64 ? "x64" : "x86")}.exe）");
        var client = GetClient(bitness, executable);
        return await client.GetEngineInfoAsync(token).ConfigureAwait(false);
    }

    private EngineHostClient GetClient(EngineBitness bitness, string executable)
    {
        lock (_gate)
        {
            if (_disposed) throw new ObjectDisposedException(nameof(EngineHostRouter));
            if (!_clients.TryGetValue(bitness, out var client))
            {
                client = new EngineHostClient(executable);
                _clients[bitness] = client;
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
