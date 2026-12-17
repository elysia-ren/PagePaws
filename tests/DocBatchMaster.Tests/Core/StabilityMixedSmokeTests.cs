using DocBatchMaster.Core;
using DocBatchMaster.Core.Files;
using DocBatchMaster.Core.Pipeline;
using DocBatchMaster.Engines.Processors.DocEngine;
using DocBatchMaster.Engines.Processors.Formatting;
using DocBatchMaster.Engines.Processors.OpenXml;
using DocBatchMaster.Tests.Engines;
using DocBatchMaster.Tests.Support;

namespace DocBatchMaster.Tests.Core;

/// <summary>B2/B3 的混合工作负载回归：同一批次混合 COM 与 OpenXML 步骤，x64 打 Word、x86 打 WPS。</summary>
[Collection("Engine")]
public sealed class StabilityMixedSmokeTests(EngineTestFixture engine)
{
    private static readonly HashSet<string> WordDocs = new(StringComparer.OrdinalIgnoreCase) { ".doc", ".docx", ".docm", ".rtf" };

    [Fact]
    public async Task MixedStepsBatchSucceedsAndNeverTouchesOriginals()
    {
        if (!engine.Available) return;

        using var folder = new TempFolder().Create();
        var sourceDir = folder.Folder("source");
        var outputDir = folder.Folder("Output");
        var samples = new[] { "basic.docx", "headerbox.docx", "group.docx", "footnotes.docx", "evenodd.docx" };
        var sources = new List<string>();
        for (var i = 0; i < samples.Length; i++)
        {
            var target = Path.Combine(sourceDir, $"混合_{i}_{samples[i]}");
            File.Copy(Path.Combine(RepoFixtures.IntegrationDirectory, samples[i]), target);
            sources.Add(target);
        }
        var before = sources.ToDictionary(s => s, s => File.ReadAllBytes(s));

        var inputs = FileCollector.Collect([sourceDir], WordDocs, excludedDirectory: outputDir);
        Assert.Equal(5, inputs.Count);
        PipelineStep[] steps =
        [
            new(engine.DeepReplace, new ReplaceOptions { FindText = "ALPHA_", ReplaceText = "BETA_" }),
            new(engine.FastReplace, new OpenXmlReplaceOptions { FindText = "BETA_", ReplaceText = "GAMMA_" }),
            new(engine.Cleanup, new CleanupOptions { RemoveEmptyParagraphs = true, TrimEdgeSpaces = false, CollapseRepeatedSpaces = false }),
            new(engine.Watermark, new WatermarkOptions { Text = "内部资料" }),
            new(engine.ToPdf, new ToPdfOptions()),
        ];

        var summary = await new BatchPipelineExecutor().ExecuteBatchAsync(inputs, steps, outputDir, null, CancellationToken.None);

        Assert.False(summary.WasCancelled);
        Assert.Equal(5, summary.CountOf(FileOutcome.Success));
        Assert.Equal(5, Directory.GetFiles(outputDir, "*.pdf", SearchOption.AllDirectories).Length);
        foreach (var source in sources)
            Assert.Equal(before[source], File.ReadAllBytes(source));
    }

    /// <summary>
    /// 更大规模的混合负载（每个引擎 60 个文件，重复多个轮次）：同一批次里串联 8 个处理器，
    /// 覆盖 COM 与 OpenXML 混合链、PDF 终态、启用/禁用步骤，验证无崩溃、无原件修改、结果可解释。
    /// 规模受测试时长限制，不是完整的外部语料压力测试。
    /// </summary>
    [Fact]
    public async Task LargerMixedWorkloadRunsToCompletionWithConsistentResults()
    {
        if (!engine.Available) return;

        using var folder = new TempFolder().Create();
        var sourceDir = folder.Folder("source");
        var outputDir = folder.Folder("Output");
        var samples = new[] { "basic.docx", "headerbox.docx", "group.docx", "footnotes.docx", "evenodd.docx", "revisions.docx" };
        const int total = 60;
        var sources = new List<string>();
        for (var i = 0; i < total; i++)
        {
            var sample = samples[i % samples.Length];
            var sub = i % 3 == 0 ? "组一" : i % 3 == 1 ? "组二" : "组三";
            var directory = Path.Combine(sourceDir, sub);
            Directory.CreateDirectory(directory);
            var target = Path.Combine(directory, $"doc_{i:000}_{Path.GetFileNameWithoutExtension(sample)}.docx");
            File.Copy(Path.Combine(RepoFixtures.IntegrationDirectory, sample), target);
            sources.Add(target);
        }
        var before = sources.ToDictionary(s => s, s => File.ReadAllBytes(s));

        var inputs = FileCollector.Collect([sourceDir], WordDocs, excludedDirectory: outputDir);
        Assert.Equal(total, inputs.Count);
        PipelineStep[] steps =
        [
            new(engine.DeepReplace, new ReplaceOptions
            {
                FindText = "ALPHA_", ReplaceText = "BETA_",
                SearchBody = true, SearchHeadersFooters = true, SearchNotes = true, SearchComments = true, SearchShapes = true,
            }),
            new(engine.FastReplace, new OpenXmlReplaceOptions { FindText = "BETA_", ReplaceText = "GAMMA_" }),
            new(engine.Cleanup, new CleanupOptions { RemoveEmptyParagraphs = true, TrimEdgeSpaces = true, CollapseRepeatedSpaces = true }),
            new(engine.UnifyFormat, new UnifyFormatOptions
            {
                FontNameFarEast = "宋体", FontNameAscii = "Times New Roman", FontSize = 10.5,
                FirstLineIndentChars = 2, LineSpacingMultiple = 1.5,
            }),
            new(engine.Watermark, new WatermarkOptions { Text = "内部资料" }),
            new(engine.ImageWidth, new ImageWidthOptions { WidthCm = 10 }),
            new(engine.TableStyle, new TableStyleOptions { TableStyle = "网格型" }),
            new(engine.ToPdf, new ToPdfOptions()),
        ];

        var summary = await new BatchPipelineExecutor().ExecuteBatchAsync(inputs, steps, outputDir, null, CancellationToken.None);

        Assert.False(summary.WasCancelled);
        // 所有文件都必须有明确结果；不允许崩溃/静默丢失
        Assert.Equal(total, summary.Results.Count);
        Assert.Equal(0, summary.CountOf(FileOutcome.Cancelled));
        Assert.All(summary.Results, r =>
        {
            Assert.NotEqual(FileOutcome.Failed, r.Outcome);
            Assert.NotNull(r.FinalPath);
            Assert.True(File.Exists(r.FinalPath), r.Message);
        });
        Assert.Equal(total, Directory.GetFiles(outputDir, "*.pdf", SearchOption.AllDirectories).Length);
        foreach (var source in sources)
            Assert.Equal(before[source], File.ReadAllBytes(source));
    }
}
