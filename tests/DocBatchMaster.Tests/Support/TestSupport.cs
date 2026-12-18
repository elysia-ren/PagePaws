using System.Diagnostics;
using DocBatchMaster.Core;
using DocBatchMaster.Core.Interfaces;
using DocBatchMaster.Core.Pipeline;

namespace DocBatchMaster.Tests.Support;

/// <summary>每个测试一个独立的临时目录，用完删除。</summary>
internal sealed class TempFolder : IDisposable
{
    public TempFolder() => FullPath = System.IO.Path.Combine(System.IO.Path.GetTempPath(), "dbm-tests-" + Guid.NewGuid().ToString("N"));

    public string FullPath { get; }

    public TempFolder Create() { Directory.CreateDirectory(FullPath); return this; }

    public string File(string relativePath, string content = "content")
    {
        var full = System.IO.Path.Combine(FullPath, relativePath);
        Directory.CreateDirectory(System.IO.Path.GetDirectoryName(full)!);
        System.IO.File.WriteAllText(full, content);
        return full;
    }

    public string Folder(string relativePath)
    {
        var full = System.IO.Path.Combine(FullPath, relativePath);
        Directory.CreateDirectory(full);
        return full;
    }

    public void Dispose()
    {
        try { Directory.Delete(FullPath, recursive: true); } catch { /* 临时目录清不掉不影响测试结论 */ }
    }
}

/// <summary>测试用目录联接（Junction）。不依赖管理员权限，必须显式删除，避免清理时误删目标目录。</summary>
internal static class TestJunction
{
    public static void Create(string linkPath, string targetPath)
    {
        var psi = new ProcessStartInfo("cmd.exe")
        {
            UseShellExecute = false,
            CreateNoWindow = true,
            RedirectStandardOutput = true,
            RedirectStandardError = true,
        };
        psi.Arguments = $"/c mklink /J \"{linkPath}\" \"{targetPath}\"";
        using var process = Process.Start(psi) ?? throw new InvalidOperationException("无法启动 cmd.exe");
        var output = process.StandardOutput.ReadToEnd() + process.StandardError.ReadToEnd();
        process.WaitForExit();
        if (process.ExitCode != 0 || !Directory.Exists(linkPath))
            throw new InvalidOperationException("无法创建 Junction：" + output);
    }

    public static void Delete(string linkPath)
    {
        if (!Directory.Exists(linkPath)) return;
        try
        {
            Directory.Delete(linkPath, recursive: false);
        }
        catch
        {
            var psi = new ProcessStartInfo("cmd.exe")
            {
                UseShellExecute = false,
                CreateNoWindow = true,
                RedirectStandardOutput = true,
                RedirectStandardError = true,
            };
            psi.Arguments = $"/c rmdir \"{linkPath}\"";
            using var process = Process.Start(psi);
            process?.WaitForExit();
        }
    }
}

internal sealed record FakeOptions;

/// <summary>测试用的处理器：行为由委托决定，并记录每次调用时看到的工作文件。</summary>
internal sealed class FakeProcessor(string id, Func<FileContext, ProcessResult> body, string[]? extensions = null)
    : FileProcessorBase<FakeOptions>, IFileParallelism
{
    public List<string> SeenWorkingPaths { get; } = new();
    /// <summary>声明的并行度；1 表示不并行（默认，兼容老测试）。</summary>
    public int ParallelFileCount { get; init; } = 1;

    public override string Id => id;
    public override string Name => id;
    public override string Category => "测试";
    public override string Description => string.Empty;
    public override IReadOnlySet<string> SupportedExtensions { get; } =
        new HashSet<string>(extensions ?? [".docx", ".pdf"], StringComparer.OrdinalIgnoreCase);

    protected override Task<ProcessResult> ExecuteAsync(FakeOptions options, FileContext context, CancellationToken token)
    {
        lock (SeenWorkingPaths) SeenWorkingPaths.Add(context.WorkingPath);
        Interlocked.Increment(ref _calls);
        return Task.FromResult(body(context));
    }

    private int _calls;

    public int Calls => Volatile.Read(ref _calls);
}

/// <summary>完全没有实现 IFileParallelism 的处理器：用于验证调度器真正退回串行。</summary>
internal sealed class NonParallelProcessor(string id, Action onCall) : FileProcessorBase<FakeOptions>
{
    public override string Id => id;
    public override string Name => id;
    public override string Category => "测试";
    public override string Description => string.Empty;
    public override IReadOnlySet<string> SupportedExtensions { get; } =
        new HashSet<string>([".docx", ".pdf"], StringComparer.OrdinalIgnoreCase);

    protected override Task<ProcessResult> ExecuteAsync(FakeOptions options, FileContext context, CancellationToken token)
    {
        onCall();
        return Task.FromResult(ProcessResult.Ok("done"));
    }
}

/// <summary>同步记录进度的 IProgress，避免 Progress&lt;T&gt; 的异步回调让断言不稳定。</summary>
internal sealed class RecordingProgress : IProgress<BatchProgress>
{
    private readonly List<BatchProgress> _items = new();
    public IReadOnlyList<BatchProgress> Items { get { lock (_items) return _items.ToArray(); } }

    public void Report(BatchProgress value) { lock (_items) _items.Add(value); }
}
