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
}
