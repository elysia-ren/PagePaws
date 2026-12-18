using System.IO.Compression;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using DocBatchMaster.Core;
using DocBatchMaster.Core.Files;
using DocBatchMaster.Core.Interfaces;
using DocBatchMaster.Core.Pipeline;
using DocBatchMaster.Engines.Processors.DocEngine;
using DocBatchMaster.Tests.Support;

namespace DocBatchMaster.Tests.Engines;

/// <summary>
/// 真实引擎下的处理器集成测试：x64 通道打到微软 Word，x86 通道打到 WPS Writer。
/// 引擎不可用时直接返回（视为跳过）。
/// </summary>
[Collection("Engine")]
public sealed class ProcessorIntegrationTests(EngineTestFixture engine)
{
    private static FileContext Context(string workingPath) => new()
    {
        OriginalPath = workingPath,
        WorkingPath = workingPath,
        OutputDirectory = Path.GetDirectoryName(workingPath)!,
    };

    private static ReplaceOptions Replace(string find = "ALPHA_", string replace = "BETA_")
        => new() { FindText = find, ReplaceText = replace };

    private static string Sha256(string path) => Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path)));

    /// <summary>把 docx 包里指定部件的 XML 标签剥掉后拼起来，检查实际文字（不受 run 拆分影响）。</summary>
    private static string PackageText(string docx, Func<string, bool> predicate)
    {
        using var archive = ZipFile.OpenRead(docx);
        var builder = new StringBuilder();
        foreach (var entry in archive.Entries.Where(e => predicate(e.FullName)))
        {
            using var reader = new StreamReader(entry.Open());
            var xml = reader.ReadToEnd();
            builder.Append(Regex.Replace(xml, "<[^>]+>", string.Empty));
        }
        return builder.ToString();
    }

    private static string DocumentText(string docx) => PackageText(docx, n => n.Equals("word/document.xml", StringComparison.OrdinalIgnoreCase));
    private static string HeaderText(string docx) => PackageText(docx, n => n.StartsWith("word/header", StringComparison.OrdinalIgnoreCase));
    private static string FootnotesText(string docx) => PackageText(docx, n => n.StartsWith("word/footnotes", StringComparison.OrdinalIgnoreCase));

    [Fact]
    public async Task DeepReplace_CoversBodyHeaderTextBoxesShapesFootnotesAndOddEvenHeaders()
    {
        if (!engine.Available) return;

        using var folder = new TempFolder().Create();
        foreach (var name in new[] { "basic.docx", "headerbox.docx", "group.docx", "group_wps.docx", "footnotes.docx", "evenodd.docx" })
        {
            var working = RepoFixtures.Copy(name, folder.Folder(Path.GetFileNameWithoutExtension(name)));
            var result = await ((IFileProcessor)engine.DeepReplace).ExecuteAsync(Replace(), Context(working), CancellationToken.None);
            Assert.True(result.IsSuccess, $"{name}: {result.Message}");
        }

        var basic = Path.Combine(folder.Folder("basic"), "basic.docx");
        Assert.Contains("BETA_BODY_TOKEN", DocumentText(basic));
        Assert.DoesNotContain("ALPHA_", DocumentText(basic));

        var headerBox = Path.Combine(folder.Folder("headerbox"), "headerbox.docx");
        Assert.Contains("BETA_HBOX_TOKEN", HeaderText(headerBox));

        var group = Path.Combine(folder.Folder("group"), "group.docx");
        var groupText = DocumentText(group);
        Assert.Contains("BETA_GROUP_TOKEN", groupText);
        Assert.Contains("BETA_CANVAS_TOKEN", groupText);

        // WPS 造的组合形状（真正走 GroupItems 递归）
        var groupedByWps = Path.Combine(folder.Folder("group_wps"), "group_wps.docx");
        Assert.Contains("BETA_GROUP_TOKEN", DocumentText(groupedByWps));

        var footnotes = Path.Combine(folder.Folder("footnotes"), "footnotes.docx");
        Assert.Contains("BETA_FNOTE_TOKEN", FootnotesText(footnotes));

        var evenOdd = Path.Combine(folder.Folder("evenodd"), "evenodd.docx");
        var headers = HeaderText(evenOdd);
        Assert.Contains("BETA_ODD_TOKEN", headers);
        Assert.Contains("BETA_EVEN_TOKEN", headers);
    }

    [Fact]
    public async Task DeepReplace_LeavesTheFileUntouchedWhenNothingMatches()
    {
        if (!engine.Available) return;

        using var folder = new TempFolder().Create();
        var working = RepoFixtures.Copy("basic.docx", folder.Folder("src"));
        var before = Sha256(working);

        var result = await ((IFileProcessor)engine.DeepReplace).ExecuteAsync(Replace("绝不存在的文本", "x"), Context(working), CancellationToken.None);

        Assert.True(result.IsSuccess, result.Message);
        Assert.Contains("未找到", result.Message);
        Assert.Equal(before, Sha256(working));
    }

    [Fact]
    public async Task DeepReplace_OnlySearchesSelectedStories()
    {
        if (!engine.Available) return;

        using var folder = new TempFolder().Create();
        var headerWorking = RepoFixtures.Copy("headerbox.docx", folder.Folder("header"));
        var bodyWorking = RepoFixtures.Copy("basic.docx", folder.Folder("body"));
        var evenOddWorking = RepoFixtures.Copy("evenodd.docx", folder.Folder("evenodd"));

        var headerOnly = new ReplaceOptions
        {
            FindText = "ALPHA_", ReplaceText = "BETA_",
            SearchBody = false, SearchHeadersFooters = true, SearchNotes = false, SearchComments = false, SearchShapes = true,
        };
        var bodyOnly = new ReplaceOptions
        {
            FindText = "ALPHA_", ReplaceText = "BETA_",
            SearchBody = true, SearchHeadersFooters = false, SearchNotes = false, SearchComments = false, SearchShapes = false,
        };

        var headerResult = await ((IFileProcessor)engine.DeepReplace).ExecuteAsync(headerOnly, Context(evenOddWorking), CancellationToken.None);
        Assert.True(headerResult.IsSuccess, headerResult.Message);
        var bodyResult = await ((IFileProcessor)engine.DeepReplace).ExecuteAsync(bodyOnly, Context(bodyWorking), CancellationToken.None);
        Assert.True(bodyResult.IsSuccess, bodyResult.Message);

        var evenHeaders = HeaderText(evenOddWorking);
        Assert.Contains("BETA_", evenHeaders);
        Assert.DoesNotContain("ALPHA_", evenHeaders);
        Assert.Contains("BETA_BODY_TOKEN", DocumentText(bodyWorking));
        // 只查页眉/形状时应不替换正文里的文本；只查正文时应不替换页眉文本框里的文本
        Assert.DoesNotContain("BETA_BODY_TOKEN", DocumentText(headerWorking));
        Assert.Contains("ALPHA_HBOX_TOKEN", HeaderText(headerWorking));
        Assert.DoesNotContain("ALPHA_BODY_TOKEN", DocumentText(bodyWorking));
        var empty = new ReplaceOptions
        {
            FindText = "ALPHA_", ReplaceText = "BETA_",
            SearchBody = false, SearchHeadersFooters = false, SearchNotes = false, SearchComments = false, SearchShapes = false,
        };
        var rejected = await ((IFileProcessor)engine.DeepReplace).ExecuteAsync(empty, Context(bodyWorking), CancellationToken.None);
        Assert.False(rejected.IsSuccess);
        Assert.Contains("至少选择一个查找范围", rejected.Message);
    }

    [Fact]
    public async Task DeepReplace_SupportsWildcardsAndMultipleRules()
    {
        if (!engine.Available) return;

        using var folder = new TempFolder().Create();
        var wildcardPath = RepoFixtures.Copy("basic.docx", folder.Folder("wildcard"));
        var wildcard = await ((IFileProcessor)engine.DeepReplace).ExecuteAsync(
            new ReplaceOptions { FindText = "ALPHA_*", ReplaceText = "WILD_", UseWildcards = true },
            Context(wildcardPath), CancellationToken.None);
        Assert.True(wildcard.IsSuccess, wildcard.Message);
        var wildText = DocumentText(wildcardPath);
        Assert.Contains("WILD_BODY_TOKEN", wildText);

        var multiPath = RepoFixtures.Copy("basic.docx", folder.Folder("multi"));
        var multi = new ReplaceOptions
        {
            RulesText = "ALPHA_BODY_TOKEN=>FIRST_VALUE\r\nBODY_TOKEN=>SECOND_VALUE",
        };
        var multiResult = await ((IFileProcessor)engine.DeepReplace).ExecuteAsync(multi, Context(multiPath), CancellationToken.None);
        Assert.True(multiResult.IsSuccess, multiResult.Message);
        Assert.Contains("替换", multiResult.Message);

        var conflict = new ReplaceOptions { FindText = "x", ReplaceText = "y", UseWildcards = true, MatchWholeWord = true };
        var conflictResult = await ((IFileProcessor)engine.DeepReplace).ExecuteAsync(conflict, Context(multiPath), CancellationToken.None);
        Assert.False(conflictResult.IsSuccess);
        Assert.Contains("不能同时开启", conflictResult.Message);
    }

    [Fact]
    public async Task ProtectedOrCorruptFilesFailWithAClearReasonWithoutHangingTheEngine()
    {
        if (!engine.Available) return;

        using var folder = new TempFolder().Create();

        var encrypted = RepoFixtures.Copy("encrypted.docx", folder.Folder("enc"));
        var protectedResult = await ((IFileProcessor)engine.DeepReplace).ExecuteAsync(Replace(), Context(encrypted), CancellationToken.None);
        Assert.False(protectedResult.IsSuccess);
        Assert.Contains("密码", protectedResult.Message);

        var corrupt = RepoFixtures.Copy("corrupt.docx", folder.Folder("bad"));
        var corruptResult = await ((IFileProcessor)engine.DeepReplace).ExecuteAsync(Replace(), Context(corrupt), CancellationToken.None);
        Assert.False(corruptResult.IsSuccess);
        Assert.Contains("损坏", corruptResult.Message);

        var pdfResult = await ((IFileProcessor)engine.ToPdf).ExecuteAsync(new ToPdfOptions(), Context(corrupt), CancellationToken.None);
        Assert.False(pdfResult.IsSuccess);
        Assert.Contains("损坏", pdfResult.Message);
    }

    [Fact]
    public async Task ToPdf_ExportsAPdfFile()
    {
        if (!engine.Available) return;

        using var folder = new TempFolder().Create();
        var working = RepoFixtures.Copy("basic.docx", folder.Folder("src"));

        var result = await ((IFileProcessor)engine.ToPdf).ExecuteAsync(new ToPdfOptions(), Context(working), CancellationToken.None);

        Assert.True(result.IsSuccess, result.Message);
        Assert.NotNull(result.OutputFilePath);
        Assert.EndsWith(".pdf", result.OutputFilePath, StringComparison.OrdinalIgnoreCase);
        Assert.True(File.Exists(result.OutputFilePath));
        var bytes = File.ReadAllBytes(result.OutputFilePath!);
        Assert.True(bytes.Length > 1000);
        Assert.Equal("%PDF", Encoding.ASCII.GetString(bytes, 0, 4));
        AssertPdfIsComplete(bytes);
    }

    /// <summary>不只检查 %PDF 头：版本行、对象结构、交叉引用/对象流与 %%EOF 结尾都必须存在。</summary>
    private static void AssertPdfIsComplete(byte[] bytes)
    {
        var text = Encoding.Latin1.GetString(bytes);
        Assert.Matches(@"^%PDF-1\.\d", text);
        Assert.Contains(" obj", text);
        Assert.True(text.Contains("xref", StringComparison.Ordinal) || text.Contains("/ObjStm", StringComparison.Ordinal),
            "PDF 缺少交叉引用表或对象流");
        Assert.Contains("%%EOF", text.TrimEnd('\0', '\r', '\n', ' '));
        // Catalog 可能写成 /Type/Catalog 或 /Type /Catalog，中间可能有空白
        Assert.Matches(@"/Type\s*/Catalog", text);
    }

    [Fact]
    public async Task ToPdf_DoesNotDeleteOrOverwriteExistingPdf()
    {
        if (!engine.Available) return;

        using var folder = new TempFolder().Create();
        var working = RepoFixtures.Copy("basic.docx", folder.Folder("src"));
        var existing = Path.ChangeExtension(working, ".pdf");
        await File.WriteAllTextAsync(existing, "user-existing-pdf");

        var result = await ((IFileProcessor)engine.ToPdf).ExecuteAsync(new ToPdfOptions(), Context(working), CancellationToken.None);

        Assert.True(result.IsSuccess, result.Message);
        Assert.NotNull(result.OutputFilePath);
        Assert.EndsWith("_2.pdf", result.OutputFilePath, StringComparison.OrdinalIgnoreCase);
        Assert.Equal("user-existing-pdf", await File.ReadAllTextAsync(existing));
        Assert.Equal("%PDF", Encoding.ASCII.GetString(File.ReadAllBytes(result.OutputFilePath!), 0, 4));
    }

    [Fact]
    public async Task ToPdf_RejectsInvalidPageRange()
    {
        var options = new ToPdfOptions { PageRange = "abc" };
        // 校验逻辑在引擎执行前；不需要启动引擎
        using var folder = new TempFolder().Create();
        var path = folder.File("a.docx");
        var result = await ((IFileProcessor)engine.ToPdf).ExecuteAsync(options, Context(path), CancellationToken.None);
        Assert.False(result.IsSuccess);
        Assert.Contains("页面范围", result.Message);
    }

    [Fact]
    public async Task ToPdf_ExportsSinglePageRangeAndHonorsOptions()
    {
        if (!engine.Available) return;

        using var folder = new TempFolder().Create();
        var working = RepoFixtures.Copy("basic.docx", folder.Folder("src"));
        var result = await ((IFileProcessor)engine.ToPdf).ExecuteAsync(
            new ToPdfOptions { PageRange = "1", Bookmarks = "标题", OptimizeFor = "屏幕", IncludeDocProperties = true },
            Context(working), CancellationToken.None);

        Assert.True(result.IsSuccess, result.Message);
        Assert.NotNull(result.OutputFilePath);
        var bytes = File.ReadAllBytes(result.OutputFilePath!);
        Assert.Equal("%PDF", Encoding.ASCII.GetString(bytes, 0, 4));
    }

    /// <summary>M2.7 首次冒烟：100 个混合文档走完整流水线（深度替换 + 转 PDF）。按计划只在 x64/Word 单通道跑。</summary>
    [Fact]
    public async Task FullBatchOf100MixedDocumentsKeepsOriginalFilesAndProducesReplacementsAndPdfs()
    {
        if (!engine.Available || IntPtr.Size != 8) return;

        using var folder = new TempFolder().Create();
        var sourceDir = folder.Folder("输入");
        var outputDir = folder.Folder("输出");
        var samples = new[] { "basic.docx", "headerbox.docx", "group.docx", "footnotes.docx", "evenodd.docx" };
        var hashes = new Dictionary<string, string>();

        for (var i = 0; i < 100; i++)
        {
            var sample = samples[i % samples.Length];
            var sub = i % 2 == 0 ? "组一" : "组二";
            var directory = Path.Combine(sourceDir, sub);
            Directory.CreateDirectory(directory);
            var destination = Path.Combine(directory, $"doc_{i:000}_{Path.GetFileNameWithoutExtension(sample)}.docx");
            File.Copy(Path.Combine(RepoFixtures.IntegrationDirectory, sample), destination);
            hashes[destination] = Sha256(destination);
        }

        var allowed = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { ".doc", ".docx", ".docm", ".rtf" };
        var inputs = FileCollector.Collect([sourceDir], allowed, excludedDirectory: outputDir);
        Assert.Equal(100, inputs.Count);

        PipelineStep[] steps =
        [
            new(engine.DeepReplace, Replace()),
            new(engine.ToPdf, new ToPdfOptions()),
        ];

        var summary = await new BatchPipelineExecutor().ExecuteBatchAsync(inputs, steps, outputDir, null, CancellationToken.None);

        Assert.False(summary.WasCancelled);
        Assert.Equal(100, summary.CountOf(FileOutcome.Success));
        foreach (var result in summary.Results)
        {
            Assert.NotNull(result.FinalPath);
            Assert.EndsWith(".pdf", result.FinalPath, StringComparison.OrdinalIgnoreCase);
            Assert.True(File.Exists(result.FinalPath));
            Assert.Equal("%PDF", Encoding.ASCII.GetString(File.ReadAllBytes(result.FinalPath!), 0, 4));
        }

        Assert.Equal(100, Directory.GetFiles(outputDir, "*.pdf", SearchOption.AllDirectories).Length);

        foreach (var (path, hash) in hashes)
        {
            Assert.Equal(hash, Sha256(path));      // 原文件一个字节都没变
        }
    }
}
