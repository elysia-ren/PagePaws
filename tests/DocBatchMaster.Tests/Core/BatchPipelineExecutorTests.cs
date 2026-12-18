using DocBatchMaster.Core;
using DocBatchMaster.Core.Files;
using DocBatchMaster.Core.Pipeline;
using DocBatchMaster.Tests.Support;

namespace DocBatchMaster.Tests.Core;

public sealed class BatchPipelineExecutorTests
{
    private static readonly HashSet<string> WordDocs = new(StringComparer.OrdinalIgnoreCase) { ".doc", ".docx" };

    private static Task<BatchSummary> Run(
        TempFolder folder, PipelineStep[] steps, string[]? sources = null,
        IProgress<BatchProgress>? progress = null, CancellationToken token = default)
    {
        var output = folder.Folder("Output");
        var inputs = FileCollector.Collect(sources ?? [folder.FullPath], WordDocs, excludedDirectory: output);
        return new BatchPipelineExecutor().ExecuteBatchAsync(inputs, steps, output, progress, token);
    }

    private static PipelineStep Step(FakeProcessor processor) => new(processor, new FakeOptions());

    private static FakeProcessor Ok(string id = "t.ok") => new(id, _ => ProcessResult.Ok("done"));

    // ---- 沙盒：原文件永不被改 ----

    [Fact]
    public async Task CopiesTheSourceIntoTheOutputFolderAndHandsTheCopyToTheProcessor()
    {
        using var folder = new TempFolder().Create();
        var source = folder.File("a.docx", "原文");
        var processor = Ok();

        var summary = await Run(folder, [Step(processor)], [source]);

        var result = Assert.Single(summary.Results);
        Assert.Equal(FileOutcome.Success, result.Outcome);
        Assert.Equal("原文", await File.ReadAllTextAsync(source));                         // 原文件没被碰
        Assert.NotEqual(Path.GetFullPath(source), result.FinalPath);
        Assert.Equal(result.FinalPath, Assert.Single(processor.SeenWorkingPaths));          // 处理器拿到的是副本
        Assert.StartsWith(folder.Folder("Output"), result.FinalPath, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public async Task ReadOnlySourceIsCopiedWritableAndSourceStaysReadOnly()
    {
        using var folder = new TempFolder().Create();
        var source = folder.File("readonly.docx", "original");
        File.SetAttributes(source, File.GetAttributes(source) | FileAttributes.ReadOnly);
        var processor = new FakeProcessor("t.write", context =>
        {
            File.WriteAllText(context.WorkingPath, "processed");
            return ProcessResult.Ok("done");
        });
        try
        {
            var summary = await Run(folder, [Step(processor)], [source]);

            var result = Assert.Single(summary.Results);
            Assert.Equal(FileOutcome.Success, result.Outcome);
            Assert.Equal("original", await File.ReadAllTextAsync(source));
            Assert.True(File.GetAttributes(source).HasFlag(FileAttributes.ReadOnly));
            Assert.True(File.Exists(result.FinalPath));
            Assert.Equal("processed", await File.ReadAllTextAsync(result.FinalPath!));
            Assert.False(File.GetAttributes(result.FinalPath!).HasFlag(FileAttributes.ReadOnly));
        }
        finally
        {
            File.SetAttributes(source, File.GetAttributes(source) & ~FileAttributes.ReadOnly);
        }
    }

    [Fact]
    public async Task RefusesToRunWhenTheOutputFolderIsTheSourceFolderOrAboveIt()
    {
        using var folder = new TempFolder().Create();
        var source = folder.File("a.docx");
        var nested = folder.File("parent/inner/b.docx");
        var executor = new BatchPipelineExecutor();
        var noSteps = Array.Empty<PipelineStep>();

        // 输出目录 = 源目录
        await Assert.ThrowsAsync<InvalidOperationException>(() =>
            executor.ExecuteBatchAsync(FileCollector.Collect([source], WordDocs), noSteps, folder.FullPath, null, CancellationToken.None));

        // 输出目录 = 源目录的上级
        await Assert.ThrowsAsync<InvalidOperationException>(() =>
            executor.ExecuteBatchAsync(FileCollector.Collect([nested], WordDocs), noSteps, folder.Folder("parent"), null, CancellationToken.None));

        Assert.Equal("content", await File.ReadAllTextAsync(source));
        Assert.Equal("content", await File.ReadAllTextAsync(nested));
    }

    [Fact]
    public async Task RejectsRelativePathThatEscapesOutputDirectory()
    {
        using var folder = new TempFolder().Create();
        var source = folder.File("a.docx", "content");
        var output = folder.Folder("Output");
        var processor = Ok();

        var summary = await new BatchPipelineExecutor().ExecuteBatchAsync(
            [new BatchInput(source, @"..\escaped.docx")],
            [Step(processor)],
            output,
            null,
            CancellationToken.None);

        var result = Assert.Single(summary.Results);
        Assert.Equal(FileOutcome.Failed, result.Outcome);
        Assert.Contains("超出输出目录", result.Message);
        Assert.Equal("content", await File.ReadAllTextAsync(source));
        Assert.False(File.Exists(Path.Combine(folder.FullPath, "escaped.docx")));
    }

    [Fact]
    public async Task AcceptsAnOutputSubfolderInsideTheSourceFolder()
    {
        using var folder = new TempFolder().Create();
        folder.File("a.docx");

        var summary = await Run(folder, [Step(Ok())]);

        Assert.Equal(FileOutcome.Success, Assert.Single(summary.Results).Outcome);
        Assert.True(File.Exists(Path.Combine(folder.Folder("Output"), "a.docx")));
    }

    [Fact]
    public async Task RebuildsTheRelativeFolderStructureInTheOutput()
    {
        using var folder = new TempFolder().Create();
        folder.File("子目录/b.docx");
        var output = folder.Folder("Output");

        var inputs = FileCollector.Collect([folder.FullPath], WordDocs, excludedDirectory: output);
        await new BatchPipelineExecutor().ExecuteBatchAsync(inputs, [Step(Ok())], output, null, CancellationToken.None);

        Assert.True(File.Exists(Path.Combine(output, "子目录", "b.docx")));
    }

    [Fact]
    public async Task SameStemDifferentExtensionInputsDoNotOverwriteEachOthersConvertedOutput()
    {
        using var folder = new TempFolder().Create();
        var doc = folder.File("合同.doc", "old-doc");
        var docx = folder.File("合同.docx", "original-docx");
        var saveAs = new FakeProcessor("t.saveas", context =>
        {
            var target = Path.ChangeExtension(context.WorkingPath, ".docx");
            File.WriteAllText(target, "converted-from-doc");
            return ProcessResult.Ok("converted", target);
        }, [".doc"]);

        var summary = await Run(folder, [Step(saveAs), Step(Ok())], [doc, docx]);

        Assert.Equal(2, summary.Results.Count);
        Assert.All(summary.Results, result => Assert.Equal(FileOutcome.Success, result.Outcome));
        Assert.Equal("converted-from-doc", await File.ReadAllTextAsync(Path.Combine(folder.Folder("Output"), "合同.docx")));
        Assert.Equal("original-docx", await File.ReadAllTextAsync(Path.Combine(folder.Folder("Output"), "合同_2.docx")));
        Assert.Equal("old-doc", await File.ReadAllTextAsync(doc));
        Assert.Equal("original-docx", await File.ReadAllTextAsync(docx));
    }

    [Fact]
    public async Task ExistingOutputFileIsPreservedAndNewResultGetsAUniqueName()
    {
        using var folder = new TempFolder().Create();
        var source = folder.File("a.docx", "new-content");
        var output = folder.Folder("Output");
        Directory.CreateDirectory(output);
        var existing = Path.Combine(output, "a.docx");
        await File.WriteAllTextAsync(existing, "old-result");

        var summary = await Run(folder, [Step(Ok())], [source]);

        var result = Assert.Single(summary.Results);
        Assert.Equal(FileOutcome.Success, result.Outcome);
        Assert.EndsWith("a_2.docx", result.FinalPath, StringComparison.OrdinalIgnoreCase);
        Assert.Equal("old-result", await File.ReadAllTextAsync(existing));
        Assert.Equal("new-content", await File.ReadAllTextAsync(result.FinalPath!));
    }

    [Fact]
    public async Task FailedStepReportsLatestIntermediatePath()
    {
        using var folder = new TempFolder().Create();
        var source = folder.File("试卷.doc", "old");
        var saveAs = new FakeProcessor("t.saveas", context =>
        {
            var target = Path.ChangeExtension(context.WorkingPath, ".docx");
            File.WriteAllText(target, "converted");
            return ProcessResult.Ok("converted", target);
        }, [".doc"]);
        var failing = new FakeProcessor("t.fail", _ => ProcessResult.Fail("后续失败"));

        var summary = await Run(folder, [Step(saveAs), Step(failing)], [source]);

        var result = Assert.Single(summary.Results);
        Assert.Equal(FileOutcome.Failed, result.Outcome);
        Assert.EndsWith(Path.Combine("Output", "试卷.docx"), result.FinalPath, StringComparison.OrdinalIgnoreCase);
        Assert.True(File.Exists(result.FinalPath));
    }

    // ---- 跳过与失败 ----

    [Fact]
    public async Task ReportsSkippedWhenNoStepAppliesToTheFile()
    {
        using var folder = new TempFolder().Create();
        folder.File("a.docx");
        var pdfOnly = new FakeProcessor("t.pdf_only", _ => ProcessResult.Ok("x"), [".pdf"]);

        var summary = await Run(folder, [Step(pdfOnly)]);

        var result = Assert.Single(summary.Results);
        Assert.Equal(FileOutcome.Skipped, result.Outcome);
        Assert.Equal(0, pdfOnly.Calls);
        Assert.Equal(1, summary.CountOf(FileOutcome.Skipped));
        Assert.Equal(0, summary.CountOf(FileOutcome.Success));
    }

    [Fact]
    public async Task CountsAStepThatSkippedButStillReportsSuccess()
    {
        using var folder = new TempFolder().Create();
        folder.File("a.docx");
        var pdfOnly = new FakeProcessor("t.pdf_only", _ => ProcessResult.Ok("x"), [".pdf"]);

        var summary = await Run(folder, [Step(Ok()), Step(pdfOnly)]);

        var result = Assert.Single(summary.Results);
        Assert.Equal(FileOutcome.Success, result.Outcome);
        Assert.Contains("跳过 1 步", result.Message);
    }

    [Fact]
    public async Task StopsTheRemainingStepsAfterAFailureAndKeepsTheIntermediateFile()
    {
        using var folder = new TempFolder().Create();
        folder.File("a.docx");
        var failing = new FakeProcessor("t.fail", _ => ProcessResult.Fail("文档受密码保护"));
        var later = Ok("t.later");

        var summary = await Run(folder, [Step(failing), Step(later)]);

        var result = Assert.Single(summary.Results);
        Assert.Equal(FileOutcome.Failed, result.Outcome);
        Assert.Contains("t.fail", result.Message);
        Assert.Contains("文档受密码保护", result.Message);
        Assert.Equal(0, later.Calls);
        Assert.True(File.Exists(result.FinalPath));         // 已经复制出来的副本留在输出目录里
    }

    [Fact]
    public async Task TurnsAnExceptionInsideAStepIntoAFailure()
    {
        using var folder = new TempFolder().Create();
        folder.File("a.docx");
        var broken = new FakeProcessor("t.broken", _ => throw new InvalidOperationException("引擎崩溃"));

        var result = Assert.Single((await Run(folder, [Step(broken)])).Results);

        Assert.Equal(FileOutcome.Failed, result.Outcome);
        Assert.Contains("引擎崩溃", result.Message);
    }

    [Fact]
    public async Task IoExceptionInsideAStepKeepsOriginalReasonInsteadOfClaimingOnlyBusy()
    {
        using var folder = new TempFolder().Create();
        folder.File("a.docx");
        var failing = new FakeProcessor("t.disk", _ => throw new IOException("磁盘空间不足"));

        var result = Assert.Single((await Run(folder, [Step(failing)])).Results);

        Assert.Equal(FileOutcome.Failed, result.Outcome);
        Assert.Contains("磁盘空间不足", result.Message);
    }

    [Fact]
    public async Task ALockedSourceFailsAloneAndTheBatchCarriesOn()
    {
        using var folder = new TempFolder().Create();
        var locked = folder.File("locked.docx");
        folder.File("ok.docx");
        using var hold = new FileStream(locked, FileMode.Open, FileAccess.ReadWrite, FileShare.None);

        var summary = await Run(folder, [Step(Ok())]);

        var lockedResult = summary.Results.Single(r => Path.GetFileName(r.Input.SourcePath) == "locked.docx");
        var okResult = summary.Results.Single(r => Path.GetFileName(r.Input.SourcePath) == "ok.docx");
        Assert.Equal(FileOutcome.Failed, lockedResult.Outcome);
        Assert.Contains("被占用", lockedResult.Message);
        Assert.Equal(FileOutcome.Success, okResult.Outcome);
    }

    // ---- 串联 ----

    [Fact]
    public async Task FeedsTheOutputOfOneStepIntoTheNext()
    {
        using var folder = new TempFolder().Create();
        folder.File("a.docx");
        string? produced = null;
        var export = new FakeProcessor("t.export", ctx =>
        {
            produced = Path.ChangeExtension(ctx.WorkingPath, ".pdf");
            File.WriteAllText(produced, "pdf");
            return ProcessResult.Ok("exported", produced);
        });
        var after = new FakeProcessor("t.after", _ => ProcessResult.Ok("x"));

        var summary = await Run(folder, [Step(export), Step(after)]);

        Assert.Equal(produced, Assert.Single(after.SeenWorkingPaths));
        Assert.Equal(produced, Assert.Single(summary.Results).FinalPath);
    }

    // ---- 并行调度（多 Worker） ----

    [Fact]
    public async Task ParallelRunNeverExceedsDeclaredLanesAndProcessesEveryFile()
    {
        using var folder = new TempFolder().Create();
        for (var i = 0; i < 12; i++) folder.File($"f{i}.docx");
        var current = 0;
        var peak = 0;
        var processor = new FakeProcessor("t.par", _ =>
        {
            var now = Interlocked.Increment(ref current);
            InterlockedMax(ref peak, now);
            Thread.Sleep(20);
            Interlocked.Decrement(ref current);
            return ProcessResult.Ok("done");
        }) { ParallelFileCount = 3 };

        var summary = await Run(folder, [Step(processor)]);

        Assert.Equal(12, summary.CountOf(FileOutcome.Success));
        Assert.InRange(Volatile.Read(ref peak), 2, 3);     // 确实并行，但绝不超过 3
    }

    [Fact]
    public async Task ParallelRunKeepsEachFilesStepOrderWithoutInterleaving()
    {
        using var folder = new TempFolder().Create();
        for (var i = 0; i < 8; i++) folder.File($"s{i}.docx");
        var events = new System.Collections.Concurrent.ConcurrentQueue<string>();
        FakeProcessor Make(string name, string tag) => new(name, context =>
        {
            events.Enqueue($"{tag}:{Path.GetFileName(context.WorkingPath)}");
            Thread.Sleep(5);
            return ProcessResult.Ok("done");
        }) { ParallelFileCount = 4 };

        var summary = await Run(folder, [Step(Make("t.first", "A")), Step(Make("t.second", "B"))]);

        Assert.Equal(8, summary.CountOf(FileOutcome.Success));
        var list = events.ToArray().ToList();
        foreach (var file in Directory.GetFiles(folder.FullPath, "s*.docx").Select(Path.GetFileName))
        {
            var a = list.IndexOf($"A:{file}");
            var b = list.IndexOf($"B:{file}");
            Assert.True(a >= 0 && b > a, $"{file} 的步骤顺序错乱：A={a} B={b}");
        }
    }

    [Fact]
    public async Task ParallelRunContinuesOtherFilesWhenOneFileFails()
    {
        using var folder = new TempFolder().Create();
        for (var i = 0; i < 6; i++) folder.File($"m{i}.docx");
        var counter = 0;
        var processor = new FakeProcessor("t.mixed", _ =>
        {
            var n = Interlocked.Increment(ref counter);
            if (n == 3) throw new InvalidOperationException("第三个文件坏了");
            Thread.Sleep(5);
            return ProcessResult.Ok("done");
        }) { ParallelFileCount = 3 };

        var summary = await Run(folder, [Step(processor)]);

        Assert.Equal(6, summary.Results.Count);
        Assert.Equal(1, summary.CountOf(FileOutcome.Failed));
        Assert.Equal(5, summary.CountOf(FileOutcome.Success));
    }

    [Fact]
    public async Task ParallelRunHonoursMidBatchCancellation()
    {
        using var folder = new TempFolder().Create();
        for (var i = 0; i < 10; i++) folder.File($"c{i}.docx");
        using var cts = new CancellationTokenSource();
        var started = 0;
        var processor = new FakeProcessor("t.cancelpar", _ =>
        {
            if (Interlocked.Increment(ref started) == 2) cts.Cancel();
            Thread.Sleep(10);
            return ProcessResult.Ok("done");
        }) { ParallelFileCount = 2 };

        var summary = await Run(folder, [Step(processor)], token: cts.Token);

        Assert.True(summary.WasCancelled);
        Assert.Equal(10, summary.Results.Count);
        Assert.True(summary.CountOf(FileOutcome.Cancelled) > 0);
        Assert.True(started <= 4, $"取消后不应继续开工：started={started}");
    }

    [Fact]
    public async Task ParallelismFallsBackToSerialWhenAnyStepDoesNotDeclareIt()
    {
        using var folder = new TempFolder().Create();
        for (var i = 0; i < 4; i++) folder.File($"x{i}.docx");
        var current = 0;
        var peak = 0;
        void Record()
        {
            var now = Interlocked.Increment(ref current);
            InterlockedMax(ref peak, now);
            Thread.Sleep(10);
            Interlocked.Decrement(ref current);
        }
        var parallel = new FakeProcessor("t.p", _ => { Record(); return ProcessResult.Ok("done"); }) { ParallelFileCount = 4 };
        var serial = new NonParallelProcessor("t.s", Record);   // 真正没有实现 IFileParallelism

        await Run(folder, [new PipelineStep(parallel, new FakeOptions()), new PipelineStep(serial, new FakeOptions())]);

        Assert.Equal(1, Volatile.Read(ref peak));
    }

    private static void InterlockedMax(ref int target, int value)
    {
        int seen;
        while (value > (seen = Volatile.Read(ref target)))
            Interlocked.CompareExchange(ref target, value, seen);
    }

    // ---- 取消 ----

    [Fact]
    public async Task MarksEverythingCancelledWhenTheTokenIsAlreadyCancelled()
    {
        using var folder = new TempFolder().Create();
        folder.File("a.docx");
        folder.File("b.docx");
        var processor = Ok();

        var summary = await Run(folder, [Step(processor)], progress: null, token: new CancellationToken(canceled: true));

        Assert.True(summary.WasCancelled);
        Assert.Equal(2, summary.CountOf(FileOutcome.Cancelled));
        Assert.Equal(0, processor.Calls);
        Assert.Empty(Directory.GetFiles(folder.Folder("Output"), "*", SearchOption.AllDirectories));    // 连副本都没建
    }

    [Fact]
    public async Task CancelsTheRestOfTheBatchWhenAStepIsCancelledMidway()
    {
        using var folder = new TempFolder().Create();
        folder.File("a.docx");
        folder.File("b.docx");
        using var cts = new CancellationTokenSource();
        var cancelling = new FakeProcessor("t.slow", _ => { cts.Cancel(); throw new OperationCanceledException(cts.Token); });

        var summary = await Run(folder, [Step(cancelling)], token: cts.Token);

        Assert.True(summary.WasCancelled);
        Assert.Equal(2, summary.CountOf(FileOutcome.Cancelled));
        Assert.Equal(0, summary.CountOf(FileOutcome.Failed));
    }

    [Fact]
    public async Task AnInternalCancellationWithoutUserCancellationIsReportedAsFailureNotSuccess()
    {
        using var folder = new TempFolder().Create();
        folder.File("a.docx");
        folder.File("b.docx");
        var internalCancel = new FakeProcessor("t.internal", _ => throw new OperationCanceledException("内部超时"));

        var summary = await Run(folder, [Step(internalCancel)]);

        Assert.False(summary.WasCancelled);
        Assert.Equal(2, summary.CountOf(FileOutcome.Failed));
        Assert.Equal(0, summary.CountOf(FileOutcome.Cancelled));
        Assert.All(summary.Results, r => Assert.Contains("处理被中断", r.Message));
    }

    [Fact]
    public async Task AFileThatFailsMidBatchDoesNotStopTheRemainingFiles()
    {
        using var folder = new TempFolder().Create();
        folder.File("a.docx");
        folder.File("b.docx");
        folder.File("c.docx");
        var calls = 0;
        var sometimesFails = new FakeProcessor("t.sometimes", _ =>
            ++calls == 2 ? throw new InvalidOperationException("第二个文件坏了") : ProcessResult.Ok("done"));

        var summary = await Run(folder, [Step(sometimesFails)]);

        Assert.Equal(3, summary.Results.Count);
        Assert.Equal(1, summary.CountOf(FileOutcome.Failed));
        Assert.Equal(2, summary.CountOf(FileOutcome.Success));
    }

    [Fact]
    public async Task MidBatchCancellationMarksRemainingFilesCancelledAndIsReported()
    {
        using var folder = new TempFolder().Create();
        folder.File("a.docx");
        folder.File("b.docx");
        folder.File("c.docx");
        using var cts = new CancellationTokenSource();
        var calls = 0;
        var cancellable = new FakeProcessor("t.cancel", _ =>
        {
            if (++calls == 1) cts.Cancel();    // 第一个文件处理中取消
            return ProcessResult.Ok("done");
        });

        var summary = await Run(folder, [Step(cancellable)], token: cts.Token);

        Assert.True(summary.WasCancelled);
        // 第一个文件处理中取消：它的步骤虽已返回，但批次结束时不再记为成功；后面两个文件根本不会交给处理器。
        Assert.Equal(3, summary.CountOf(FileOutcome.Cancelled));
        Assert.Equal(0, summary.CountOf(FileOutcome.Success));
        Assert.Equal(1, calls);
    }

    // ---- 进度 ----

    [Fact]
    public async Task ReportsProgressOncePerFileInOrder()
    {
        using var folder = new TempFolder().Create();
        folder.File("a.docx");
        folder.File("b.docx");
        folder.File("c.docx");
        var progress = new RecordingProgress();

        await Run(folder, [Step(Ok())], progress: progress);

        Assert.Equal(new[] { 1, 2, 3 }, progress.Items.Select(p => p.CurrentIndex).ToArray());
        Assert.All(progress.Items, p => Assert.Equal(3, p.TotalCount));
    }
}
