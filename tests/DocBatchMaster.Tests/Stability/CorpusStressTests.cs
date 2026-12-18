using System.Diagnostics;
using System.Text;
using DocBatchMaster.Core;
using DocBatchMaster.Core.Interfaces;
using DocBatchMaster.Core.Pipeline;
using DocBatchMaster.Engines.Com;
using DocBatchMaster.Tests.Engines;
using DocBatchMaster.Engines.Hosting;
using DocBatchMaster.Engines.Processors.DocEngine;
using DocBatchMaster.Engines.Processors.Formatting;
using DocBatchMaster.Engines.Processors.OpenXml;

namespace DocBatchMaster.Tests.Stability;

/// <summary>
/// 用本地真实语料转换出的聚合 Word（每份约 5–10 页）做大规模压力测试。
/// 默认跳过；设置 DBM_RUN_CORPUS_STRESS=1 才运行。
/// 语料目录通过 DBM_CORPUS_DIR 指定（默认仓库下 stress-output/corpus），输出目录 DBM_CORPUS_OUTPUT
/// （默认 stress-output/run-&lt;时间&gt;），报告写到 DBM_CORPUS_REPORT（默认 stress-output/report-&lt;时间&gt;.md）。
/// 语料与测试输出都在 .gitignore 中，不会被提交。
/// 不需要外部语料：本类只依赖目录里已有的真实语料 docx 和本机已安装的 Word/WPS。
/// </summary>
[Collection("Engine")]
public sealed class CorpusStressTests
{
    private sealed record Metrics(long WorkingSet, int Handles);

    private static Metrics ReadMetrics(int processId)
    {
        using var process = Process.GetProcessById(processId);
        process.Refresh();
        return new Metrics(process.WorkingSet64, process.HandleCount);
    }

    private static Metrics? ReadMetricsOrNull(int processId)
    {
        try { return ReadMetrics(processId); }
        catch (Exception) { return null; }     // 进程可能刚好被回收
    }

    private static bool IsProcessAlive(int processId)
    {
        try
        {
            using var process = Process.GetProcessById(processId);
            return !process.HasExited;
        }
        catch (Exception) { return false; }
    }

    private static string OutputDirectory => Environment.GetEnvironmentVariable("DBM_CORPUS_OUTPUT")
        ?? Path.Combine(FindRepoRoot(), "stress-output", "run-" + DateTime.Now.ToString("yyyyMMdd_HHmmss"));

    private static string ReportPath => Environment.GetEnvironmentVariable("DBM_CORPUS_REPORT")
        ?? Path.Combine(Path.GetDirectoryName(OutputDirectory) ?? ".", "report-" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + ".md");

    private static string FindRepoRoot()
    {
        var directory = new DirectoryInfo(AppContext.BaseDirectory);
        while (directory is not null)
        {
            if (Directory.Exists(Path.Combine(directory.FullName, "tests", "fixtures"))) return directory.FullName;
            directory = directory.Parent;
        }
        throw new DirectoryNotFoundException("找不到仓库根目录");
    }

    private static string CorpusDirectory => Environment.GetEnvironmentVariable("DBM_CORPUS_DIR")
        ?? Path.Combine(FindRepoRoot(), "stress-output", "corpus");

    private static string Tag => IntPtr.Size == 8 ? "x64-Word" : "x86-WPS";

    private static PipelineStep[] BuildSteps(EngineTestFixture engine, string kind) => kind switch
    {
        // 真实语料：8 个步骤混合，其中包括只对带表格/图片文档有实际改动的步骤（纯文本语料上会成功返回“未改动”）。
        "real" =>
        [
            new(engine.DeepReplace, new ReplaceOptions { FindText = "ALPHA_TOKEN", ReplaceText = "BETA_TOKEN" }),
            new(engine.FastReplace, new OpenXmlReplaceOptions { FindText = "BETA_TOKEN", ReplaceText = "GAMMA_TOKEN" }),
            new(engine.Cleanup, new CleanupOptions { RemoveEmptyParagraphs = true, TrimEdgeSpaces = true, CollapseRepeatedSpaces = true }),
            new(engine.UnifyFormat, new UnifyFormatOptions
            {
                FontNameFarEast = "宋体", FontNameAscii = "Times New Roman", FontSize = 10.5,
                FirstLineIndentChars = 2, LineSpacingMultiple = 1.5, SpaceBefore = 0, SpaceAfter = 0,
            }),
            new(engine.Watermark, new WatermarkOptions { Text = "内部资料" }),
            new(engine.ImageWidth, new ImageWidthOptions { WidthCm = 10 }),
            new(engine.TableStyle, new TableStyleOptions { TableStyle = "网格型" }),
            new(engine.ToPdf, new ToPdfOptions()),
        ],
        // 合成混合样本：每份都带表格和图片，覆盖全部 11 个处理器。
        "mixed" =>
        [
            new(engine.DeepReplace, new ReplaceOptions { FindText = "ALPHA_TOKEN", ReplaceText = "BETA_TOKEN" }),
            new(engine.FastReplace, new OpenXmlReplaceOptions { FindText = "BETA_TOKEN", ReplaceText = "GAMMA_TOKEN" }),
            new(engine.CleanMetadata, new CleanMetadataOptions
            {
                ClearCoreProperties = true, ClearAppProperties = true, RemoveCustomProperties = true,
                RemoveComments = false, RemoveRevisions = false,
            }),
            new(engine.ExtractImages, new ExtractImagesOptions { MinSizeBytes = 0 }),
            new(engine.Cleanup, new CleanupOptions { RemoveEmptyParagraphs = true, TrimEdgeSpaces = true, CollapseRepeatedSpaces = true }),
            new(engine.UnifyFormat, new UnifyFormatOptions
            {
                FontNameFarEast = "宋体", FontNameAscii = "Times New Roman", FontSize = 10.5,
                FirstLineIndentChars = 2, LineSpacingMultiple = 1.5,
            }),
            new(engine.Watermark, new WatermarkOptions { Text = "内部资料" }),
            new(engine.ImageWidth, new ImageWidthOptions { WidthCm = 10, IncludeFloatingImages = true }),
            new(engine.TableStyle, new TableStyleOptions { TableStyle = "网格型", AutoFit = "按窗口" }),
            new(engine.SaveAsDocx, new SaveAsDocxOptions()),
            new(engine.ToPdf, new ToPdfOptions()),
        ],
        _ => throw new ArgumentException(kind),
    };

    /// <summary>分批运行整个语料目录；返回每批结果和进程指标。</summary>
    private static async Task RunCorpusAsync(
        EngineTestFixture engine,
        string corpusDir,
        string outputDir,
        string kind,
        int limit,
        int batchSize,
        string reportFile,
        string? filter = null,
        int? maxFilesOverride = null)
    {
        var all = Directory.EnumerateFiles(corpusDir, "*.docx", SearchOption.AllDirectories)
            .OrderBy(p => p, StringComparer.OrdinalIgnoreCase)
            .ToList();
        if (filter is not null) all = all.Where(p => Path.GetFileName(p).StartsWith(filter, StringComparison.OrdinalIgnoreCase)).ToList();
        if (limit > 0 && all.Count > limit) all = all.Take(limit).ToList();
        if (all.Count == 0) throw new InvalidOperationException($"语料目录里没有 .docx：{corpusDir}");

        Directory.CreateDirectory(outputDir);
        var steps = BuildSteps(engine, kind);
        var report = new StringBuilder();
        report.AppendLine($"# 语料压力测试报告（{kind}，{Tag}）");
        report.AppendLine($"- 开始时间：{DateTime.Now:yyyy-MM-dd HH:mm:ss}");
        report.AppendLine($"- 语料目录：{corpusDir}，文件数：{all.Count}");
        report.AppendLine($"- 步骤：{string.Join(" → ", steps.Select(s => s.Processor.Name))}");
        report.AppendLine($"- 并行通道：{engine.Router.Lanes}，各步声明并行度：{string.Join("/", steps.Select(s => (s.Processor as IFileParallelism)?.ParallelFileCount.ToString() ?? "串行"))}");
        report.AppendLine();
        report.AppendLine("| 批次 | 文件数 | 耗时 | 成功 | 跳过 | 失败 | 取消 | 宿主峰值MB(运行中采样) | 宿主句柄峰值 | 引擎峰值MB(运行中采样) | 引擎句柄峰值 | 引擎PID变化 |");
        report.AppendLine("|---|---|---|---|---|---|---|---|---|---|---|---|");

        var failures = new List<string>();
        var totalSuccess = 0;
        var totalFailed = 0;
        var totalSkipped = 0;
        var totalCancelled = 0;
        var totalFiles = 0;
        var beforeWord = Process.GetProcessesByName(IntPtr.Size == 8 ? "WINWORD" : "wps").Select(p => p.Id).ToHashSet();
        var startedAt = DateTime.Now;
        var enginePidChanges = 0;
        var batchIndex = 0;
        var executor = new BatchPipelineExecutor();
        foreach (var chunk in Chunk(all, batchSize))
        {
            batchIndex++;
            // 运行期间被动采样：只读双方已有的进程状态，不启动引擎、不排队任务。
            var peakHostWorkingSet = 0L;
            var peakHostHandles = 0;
            var peakEngineWorkingSet = 0L;
            var peakEngineHandles = 0;
            var lastEnginePids = new HashSet<int>();
            var pidChangesThisBatch = 0;
            var sampling = true;
            var sampler = Task.Run(async () =>
            {
                while (Volatile.Read(ref sampling))
                {
                    foreach (var pid in engine.Router.RunningHostProcessIds())
                    {
                        if (ReadMetricsOrNull(pid) is not { } m) continue;
                        peakHostWorkingSet = Math.Max(peakHostWorkingSet, m.WorkingSet);
                        peakHostHandles = Math.Max(peakHostHandles, m.Handles);
                    }
                    IReadOnlyList<int> enginePids = Array.Empty<int>();
                    try { enginePids = await engine.Router.EngineProcessIdsAsync().ConfigureAwait(false); }
                    catch (Exception) { }
                    var current = enginePids.ToHashSet();
                    if (lastEnginePids.Count > 0 && current.Count > 0 && !current.Overlaps(lastEnginePids)) pidChangesThisBatch++;
                    if (current.Count > 0) lastEnginePids = current;
                    foreach (var pid in enginePids)
                    {
                        if (ReadMetricsOrNull(pid) is not { } m) continue;
                        peakEngineWorkingSet = Math.Max(peakEngineWorkingSet, m.WorkingSet);
                        peakEngineHandles = Math.Max(peakEngineHandles, m.Handles);
                    }
                    await Task.Delay(500).ConfigureAwait(false);
                }
            });
            var stopwatch = Stopwatch.StartNew();
            var inputs = chunk.Select((path, i) => new BatchInput(path, Path.Combine($"b{batchIndex:000}", $"{i:00000}_{Path.GetFileName(path)}"))).ToList();
            var summary = await executor.ExecuteBatchAsync(inputs, steps, Path.Combine(outputDir, $"batch{batchIndex:000}"), null, CancellationToken.None);
            stopwatch.Stop();
            Volatile.Write(ref sampling, false);
            await sampler.ConfigureAwait(false);
            enginePidChanges += pidChangesThisBatch;
            var success = summary.CountOf(FileOutcome.Success);
            var skipped = summary.CountOf(FileOutcome.Skipped);
            var failed = summary.CountOf(FileOutcome.Failed);
            var cancelled = summary.CountOf(FileOutcome.Cancelled);
            totalSuccess += success;
            totalFailed += failed;
            totalSkipped += skipped;
            totalCancelled += cancelled;
            totalFiles += summary.Results.Count;
            foreach (var f in summary.Results.Where(r => r.Outcome == FileOutcome.Failed).Take(20))
                failures.Add($"batch{batchIndex:000} {f.Input.RelativePath}: {f.Message}");
            report.AppendLine($"| {batchIndex} | {summary.Results.Count} | {stopwatch.Elapsed.TotalSeconds:F1}s | {success} | {skipped} | {failed} | {cancelled} | "
                + $"{peakHostWorkingSet / 1048576.0:F0} | {peakHostHandles} | {peakEngineWorkingSet / 1048576.0:F0} | {peakEngineHandles} | {pidChangesThisBatch} |");
            File.WriteAllText(reportFile, report.ToString(), new UTF8Encoding(true));
            Console.WriteLine($"[{Tag}] batch {batchIndex}: {success}/{summary.Results.Count} ok, {failed} failed, {skipped} skipped, {stopwatch.Elapsed.TotalSeconds:F1}s");
        }

        // 多通道时真正跑任务的是 fixture 路由器里的宿主：先记下本次测试创建的宿主和引擎 PID，
        // 再释放并只检查这些 PID 是否残留（不按进程名检查整台机器，避免误判另一个正在运行的实例）。
        var createdHostPids = engine.Router.RunningHostProcessIds().ToList();
        var createdEnginePids = (await engine.Router.EngineProcessIdsAsync().ConfigureAwait(false)).ToList();
        engine.Router.Dispose();
        // 引擎进程退出是异步的（宿主关闭 COM 后 Word 可能还要几秒才真正退出），轮询最多 30 秒再下结论。
        var hostAliveAfterDispose = false;
        List<int> leftoverEngines = [];
        for (var attempt = 0; attempt < 30; attempt++)
        {
            await Task.Delay(1000);
            hostAliveAfterDispose = createdHostPids.Any(IsProcessAlive);
            leftoverEngines = createdEnginePids.Where(IsProcessAlive).ToList();
            if (!hostAliveAfterDispose && leftoverEngines.Count == 0) break;
        }
        report.AppendLine();
        report.AppendLine($"- 结束时间：{DateTime.Now:yyyy-MM-dd HH:mm:ss}，总耗时：{(DateTime.Now - startedAt).TotalSeconds:F1}s");
        report.AppendLine($"- 合计：{totalFiles} 个文件，成功 {totalSuccess}，失败 {totalFailed}，跳过 {totalSkipped}，取消 {totalCancelled}；引擎 PID 变化（真实重启）{enginePidChanges} 次");
        report.AppendLine($"- 释放后本次测试创建的宿主仍存活：{hostAliveAfterDispose}；本次测试创建的引擎仍存活：{leftoverEngines.Count} {string.Join(",", leftoverEngines)}");
        if (failures.Count > 0)
        {
            report.AppendLine();
            report.AppendLine("## 失败明细（最多 20 条）");
            foreach (var failure in failures) report.AppendLine("- " + failure);
        }
        File.WriteAllText(reportFile, report.ToString(), new UTF8Encoding(true));
        Assert.Equal(0, totalFailed);
        Assert.Equal(0, totalCancelled);
        Assert.Equal(all.Count, totalFiles);
        Assert.False(hostAliveAfterDispose, "释放后宿主进程仍存活");
    }

    private static IEnumerable<List<string>> Chunk(List<string> items, int size)
    {
        for (var i = 0; i < items.Count; i += size)
            yield return items.GetRange(i, Math.Min(size, items.Count - i));
    }

    private static int EnvInt(string name, int fallback)
        => int.TryParse(Environment.GetEnvironmentVariable(name), out var value) && value >= 0 ? value : fallback;

    private static async Task RunIfEnabled(string kind, string subdir, string reportSuffix)
    {
        if (Environment.GetEnvironmentVariable("DBM_RUN_CORPUS_STRESS") != "1") return;
        using var fixture = new EngineTestFixture();
        var corpusDir = Path.Combine(CorpusDirectory, subdir);
        var outDir = Path.Combine(OutputDirectory, kind);
        var report = Path.ChangeExtension(ReportPath, null) + $"-{kind}-{Tag}{reportSuffix}.md";
        var limit = EnvInt("DBM_CORPUS_LIMIT", 0);
        var batchSize = EnvInt("DBM_CORPUS_BATCH", kind == "mixed" ? 100 : 200);
        await RunCorpusAsync(fixture, corpusDir, outDir, kind, limit, batchSize, report);
    }
    [Fact]
    public Task RealCorpusNewsStress() => RunIfEnabled("real", "news", "");

    [Fact]
    public Task RealCorpusJournalStress() => RunIfEnabled("real", "journal", "");

    [Fact]
    public Task SyntheticMixedStress() => RunIfEnabled("mixed", "mixed", "");
}
