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

internal sealed record FakeOptions;

/// <summary>测试用的处理器：行为由委托决定，并记录每次调用时看到的工作文件。</summary>
internal sealed class FakeProcessor(string id, Func<FileContext, ProcessResult> body, string[]? extensions = null)
    : FileProcessorBase<FakeOptions>
{
    public List<string> SeenWorkingPaths { get; } = new();
    public int Calls { get; private set; }

    public override string Id => id;
    public override string Name => id;
    public override string Category => "测试";
    public override string Description => string.Empty;
    public override IReadOnlySet<string> SupportedExtensions { get; } =
        new HashSet<string>(extensions ?? [".docx", ".pdf"], StringComparer.OrdinalIgnoreCase);

    protected override Task<ProcessResult> ExecuteAsync(FakeOptions options, FileContext context, CancellationToken token)
    {
        lock (SeenWorkingPaths) SeenWorkingPaths.Add(context.WorkingPath);
        Calls++;
        return Task.FromResult(body(context));
    }
}

/// <summary>同步记录进度的 IProgress，避免 Progress&lt;T&gt; 的异步回调让断言不稳定。</summary>
internal sealed class RecordingProgress : IProgress<BatchProgress>
{
    private readonly List<BatchProgress> _items = new();
    public IReadOnlyList<BatchProgress> Items { get { lock (_items) return _items.ToArray(); } }

    public void Report(BatchProgress value) { lock (_items) _items.Add(value); }
}
