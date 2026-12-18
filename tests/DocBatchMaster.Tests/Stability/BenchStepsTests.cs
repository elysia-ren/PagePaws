using System.Diagnostics;
using System.Text;
using DocBatchMaster.Core;
using DocBatchMaster.Core.Pipeline;
using DocBatchMaster.Engines.Com;
using DocBatchMaster.Engines.Hosting;
using DocBatchMaster.Engines.Processors.DocEngine;
using DocBatchMaster.Engines.Processors.Formatting;
using DocBatchMaster.Engines.Processors.OpenXml;
using DocBatchMaster.Tests.Engines;

namespace DocBatchMaster.Tests.Stability;

[Collection("Engine")]
public sealed class BenchStepsTests(EngineTestFixture engine)
{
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

    [Fact]
    public async Task BenchmarkEachStepOnRealCorpusDocs()
    {
        if (Environment.GetEnvironmentVariable("DBM_RUN_BENCH") != "1") return;
        var root = FindRepoRoot();
        var corpus = Path.Combine(root, "stress-output", "corpus", "news");
        var outFile = Path.Combine(root, "stress-output", "bench.txt");
        var report = new StringBuilder();
        var files = Directory.EnumerateFiles(corpus, "*.docx").OrderBy(p => p).Take(3).ToList();
        var output = Path.Combine(root, "stress-output", "bench-out");
        if (Directory.Exists(output)) Directory.Delete(output, true);
        Directory.CreateDirectory(output);
        var steps = new (string Name, Func<PipelineStep> Make)[]
        {
            ("deep_replace", () => new(engine.DeepReplace, new ReplaceOptions { FindText = "ALPHA_TOKEN", ReplaceText = "BETA_TOKEN" })),
            ("fast_replace", () => new(engine.FastReplace, new OpenXmlReplaceOptions { FindText = "BETA_TOKEN", ReplaceText = "GAMMA_TOKEN" })),
            ("cleanup", () => new(engine.Cleanup, new CleanupOptions { RemoveEmptyParagraphs = true, TrimEdgeSpaces = true, CollapseRepeatedSpaces = true })),
            ("unify_format", () => new(engine.UnifyFormat, new UnifyFormatOptions { FontNameFarEast = "宋体", FontNameAscii = "Times New Roman", FontSize = 10.5, FirstLineIndentChars = 2, LineSpacingMultiple = 1.5 })),
            ("watermark", () => new(engine.Watermark, new WatermarkOptions { Text = "内部资料" })),
            ("image_width", () => new(engine.ImageWidth, new ImageWidthOptions { WidthCm = 10 })),
            ("table_style", () => new(engine.TableStyle, new TableStyleOptions { TableStyle = "网格型" })),
            ("to_pdf", () => new(engine.ToPdf, new ToPdfOptions())),
            ("clean_metadata", () => new(engine.CleanMetadata, new CleanMetadataOptions { ClearCoreProperties = true, ClearAppProperties = true, RemoveCustomProperties = true, RemoveComments = false, RemoveRevisions = false })),
            ("extract_images", () => new(engine.ExtractImages, new ExtractImagesOptions { MinSizeBytes = 0 })),
            ("save_as_docx", () => new(engine.SaveAsDocx, new SaveAsDocxOptions())),
        };
        var executor = new BatchPipelineExecutor();
        foreach (var (name, make) in steps)
        {
            var sw = Stopwatch.StartNew();
            var inputs = files.Select((p, i) => new BatchInput(p, $"{name}/{i}_{Path.GetFileName(p)}")).ToList();
            var summary = await executor.ExecuteBatchAsync(inputs, [make()], output, null, CancellationToken.None);
            sw.Stop();
            var line = $"{name,-16} total={sw.Elapsed.TotalSeconds,6:F1}s per_doc={sw.Elapsed.TotalSeconds / files.Count,6:F2}s ok={summary.CountOf(FileOutcome.Success)} fail={summary.CountOf(FileOutcome.Failed)} msg={summary.Results.FirstOrDefault()?.Message}";
            report.AppendLine(line);
            Console.WriteLine(line);
            File.WriteAllText(outFile, report.ToString(), new UTF8Encoding(true));
        }
    }
}
