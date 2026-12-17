using DocBatchMaster.Core;
using DocBatchMaster.Core.Files;
using DocBatchMaster.Core.Pipeline;
using DocBatchMaster.Tests.Support;

namespace DocBatchMaster.Tests.Core;

/// <summary>输出目录守卫必须按真实物理路径识别 Junction/符号链接，而不是只比较字符串前缀。</summary>
public sealed class PathIdentityTests
{
    private static readonly HashSet<string> WordDocs = new(StringComparer.OrdinalIgnoreCase) { ".doc", ".docx" };

    [Fact]
    public void OutputJunctionPointingAtSourceDirectoryIsRejected()
    {
        using var folder = new TempFolder().Create();
        var sourceDir = folder.Folder("source");
        var source = folder.File("source/a.docx", "original");
        var alias = Path.Combine(folder.FullPath, "alias");
        TestJunction.Create(alias, sourceDir);
        try
        {
            var problem = BatchPipelineExecutor.Validate([new BatchInput(source, "a.docx")], alias);

            Assert.NotNull(problem);
            Assert.Contains("输出目录", problem);
            Assert.Equal("original", File.ReadAllText(source));
        }
        finally
        {
            TestJunction.Delete(alias);
        }
    }

    [Fact]
    public void OutputJunctionPointingAtSourceParentIsRejected()
    {
        using var folder = new TempFolder().Create();
        var parent = folder.Folder("parent");
        var source = folder.File("parent/inner/a.docx", "original");
        var alias = Path.Combine(folder.FullPath, "alias");
        TestJunction.Create(alias, parent);
        try
        {
            var problem = BatchPipelineExecutor.Validate([new BatchInput(source, "a.docx")], alias);

            Assert.NotNull(problem);
            Assert.Contains("输出目录", problem);
        }
        finally
        {
            TestJunction.Delete(alias);
        }
    }

    [Fact]
    public void OutputJunctionPointingAtASubdirectoryInsideSourceIsAllowed()
    {
        using var folder = new TempFolder().Create();
        var source = folder.File("source/a.docx", "original");
        var realOutput = folder.Folder("source/Output");
        var alias = Path.Combine(folder.FullPath, "alias");
        TestJunction.Create(alias, realOutput);
        try
        {
            var problem = BatchPipelineExecutor.Validate([new BatchInput(source, "a.docx")], alias);

            Assert.Null(problem);
        }
        finally
        {
            TestJunction.Delete(alias);
        }
    }

    [Fact]
    public void FileCollectorExcludesOutputDirectoryReachedThroughJunction()
    {
        using var folder = new TempFolder().Create();
        var sourceRoot = folder.Folder("source");
        folder.File("source/a.docx");
        folder.File("source/Output/上次产物.docx");
        var alias = Path.Combine(folder.FullPath, "output-alias");
        TestJunction.Create(alias, folder.Folder("source/Output"));
        try
        {
            var inputs = FileCollector.Collect([sourceRoot], WordDocs, excludedDirectory: alias);

            var input = Assert.Single(inputs);
            Assert.Equal("a.docx", input.RelativePath);
        }
        finally
        {
            TestJunction.Delete(alias);
        }
    }

    [Fact]
    public void FileCollectorDeduplicatesSameFileReachedThroughJunction()
    {
        using var folder = new TempFolder().Create();
        folder.File("source/a.docx");
        var alias = Path.Combine(folder.FullPath, "source-alias");
        TestJunction.Create(alias, folder.Folder("source"));
        try
        {
            var inputs = FileCollector.Collect([folder.Folder("source"), alias], WordDocs);

            Assert.Single(inputs);
        }
        finally
        {
            TestJunction.Delete(alias);
        }
    }

    [Fact]
    public void AncestorIdentityWalkFindsGrandparentDirectory()
    {
        using var folder = new TempFolder().Create();
        var source = folder.File("parent/inner/a.docx");
        var grandparent = folder.Folder("parent");
        Assert.True(PathIdentity.TryResolveExisting(grandparent, out var resolved, out var error), error);
        var identity = resolved.Identity ?? throw new InvalidOperationException("没有取到目录 File ID");

        var cache = new Dictionary<string, ResolvedPath?>(StringComparer.OrdinalIgnoreCase);

        Assert.True(PathIdentity.HasAncestorDirectoryWithIdentity(source, identity, cache));
        Assert.False(PathIdentity.HasAncestorDirectoryWithIdentity(source, new PathFileIdentity(1, 2, 3), cache));
    }

    [Fact]
    public void ValidateFailsClosedWhenOutputPathCannotBeResolved()
    {
        using var folder = new TempFolder().Create();
        var source = folder.File("a.docx");
        var blocker = folder.File("not-a-directory");

        var problem = BatchPipelineExecutor.Validate([new BatchInput(source, "a.docx")], Path.Combine(blocker, "Output"));

        Assert.NotNull(problem);
        Assert.Contains("无法确认输出目录", problem);
    }

    [Fact]
    public async Task OutputJunctionSwappedDuringBatchIsCaughtBeforeSecondFileIsCopied()
    {
        using var folder = new TempFolder().Create();
        var sourceRoot = folder.Folder("source");
        var a = folder.File("source/a.docx", "original-a");
        var b = folder.File("source/b.docx", "original-b");
        var output = folder.Folder("Output");
        var movedOutput = folder.FullPath + "-Output-moved";
        var swapped = false;
        var processor = new FakeProcessor("t.swap", context =>
        {
            if (!swapped)
            {
                swapped = true;
                Directory.Move(context.OutputDirectory, movedOutput);
                TestJunction.Create(context.OutputDirectory, sourceRoot);
            }
            return ProcessResult.Ok("done");
        });

        try
        {
            var summary = await new BatchPipelineExecutor().ExecuteBatchAsync(
                [new BatchInput(a, "a.docx"), new BatchInput(b, "b.docx")],
                [new PipelineStep(processor, new FakeOptions())],
                output,
                null,
                CancellationToken.None);

            Assert.Equal(FileOutcome.Success, summary.Results[0].Outcome);
            Assert.Equal(FileOutcome.Failed, summary.Results[1].Outcome);
            Assert.Contains("输出目录安全校验失败", summary.Results[1].Message);
            Assert.Equal("original-a", await File.ReadAllTextAsync(a));
            Assert.Equal("original-b", await File.ReadAllTextAsync(b));
            Assert.False(File.Exists(Path.Combine(sourceRoot, "b_2.docx")));
        }
        finally
        {
            TestJunction.Delete(output);
        }
    }

    [Fact]
    public void CreatedWorkingCopyIsDeletedThroughItsHandleEvenIfThePathIsSwapped()
    {
        using var folder = new TempFolder().Create();
        var realDir = folder.Folder("real");
        var requested = Path.Combine(realDir, "a.docx");
        using var source = new MemoryStream(System.Text.Encoding.UTF8.GetBytes("工作副本内容"));
        var handle = PathIdentity.CreateNewFileForWrite(requested, out _, out var error);
        Assert.True(handle is not null, error);
        PathIdentity.CopyStreamToHandle(source, handle!);

        // 句柄打开期间目录不能被改名/重定向（这正是清理安全的前提）：
        // 清理只会删掉句柄指向的这个文件，不会受之后路径变化影响。
        Assert.ThrowsAny<IOException>(() => Directory.Move(realDir, folder.FullPath + "-moved"));

        Assert.True(PathIdentity.TryMarkForDeletion(handle!));
        handle!.Dispose();

        Assert.False(File.Exists(requested));
    }

    [Fact]
    public void CreateNewFileForWriteNeverOverwritesAnExistingFile()
    {
        using var folder = new TempFolder().Create();
        var path = folder.File("existing.docx", "原内容");

        var handle = PathIdentity.CreateNewFileForWrite(path, out var code, out _);

        Assert.Null(handle);
        Assert.Equal(PathIdentity.ErrorFileExists, code);
        Assert.Equal("原内容", File.ReadAllText(path));
    }

    [Fact]
    public async Task ProductRedirectedOutsideTheOutputRootByAnInnerJunctionIsRejected()
    {
        using var folder = new TempFolder().Create();
        var source = folder.File("source/a.docx", "original");
        var output = folder.Folder("Output");
        var outside = folder.Folder("outside");
        var inner = Path.Combine(output, "inner");
        Directory.CreateDirectory(output);
        TestJunction.Create(inner, outside);
        var escape = new FakeProcessor("t.escape", context =>
        {
            // 模拟处理器把产物写到输出目录内部 Junction 指向的外部目录
            var target = Path.Combine(context.OutputDirectory, "inner", "escaped.pdf");
            File.WriteAllText(target, "escaped");
            return ProcessResult.Ok("done", target);
        });

        try
        {
            var summary = await new BatchPipelineExecutor().ExecuteBatchAsync(
                [new BatchInput(source, "a.docx")],
                [new PipelineStep(escape, new FakeOptions())],
                output,
                null,
                CancellationToken.None);

            var result = Assert.Single(summary.Results);
            Assert.Equal(FileOutcome.Failed, result.Outcome);
            Assert.Contains("不在输出目录内", result.Message);
            Assert.Equal("original", File.ReadAllText(source));
        }
        finally
        {
            TestJunction.Delete(inner);
        }
    }

    [Fact]
    public async Task InitialWorkingCopyCreatedThroughAnInnerJunctionIsRejectedBeforeTheProcessorRuns()
    {
        using var folder = new TempFolder().Create();
        var source = folder.File("source/a.docx", "original");
        var output = folder.Folder("Output");
        var outside = folder.Folder("outside");
        var inner = Path.Combine(output, "inner");
        Directory.CreateDirectory(output);
        TestJunction.Create(inner, outside);
        var processor = new FakeProcessor("t.never", _ => ProcessResult.Ok("should not run"));

        try
        {
            var summary = await new BatchPipelineExecutor().ExecuteBatchAsync(
                [new BatchInput(source, Path.Combine("inner", "a.docx"))],
                [new PipelineStep(processor, new FakeOptions())],
                output,
                null,
                CancellationToken.None);

            var result = Assert.Single(summary.Results);
            Assert.Equal(FileOutcome.Failed, result.Outcome);
            Assert.Contains("实际不在输出目录内", result.Message);
            Assert.Empty(processor.SeenWorkingPaths);              // 处理器根本没拿到文件
            Assert.Empty(Directory.GetFiles(outside, "*", SearchOption.AllDirectories));   // 外部目录没有留下副本
            Assert.Equal("original", File.ReadAllText(source));
        }
        finally
        {
            TestJunction.Delete(inner);
        }
    }

}
