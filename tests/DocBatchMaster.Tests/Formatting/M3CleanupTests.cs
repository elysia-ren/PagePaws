using System.IO.Compression;
using System.Text.RegularExpressions;
using DocBatchMaster.Core;
using DocBatchMaster.Core.Interfaces;
using DocBatchMaster.Engines.Processors.Formatting;
using DocBatchMaster.Tests.Engines;
using DocBatchMaster.Tests.Support;

namespace DocBatchMaster.Tests.Formatting;

[Collection("Engine")]
public sealed class M3CleanupTests(EngineTestFixture engine)
{
    private static FileContext Context(string workingPath) => new()
    {
        OriginalPath = workingPath,
        WorkingPath = workingPath,
        OutputDirectory = Path.GetDirectoryName(workingPath)!,
    };

    private static List<string> ReadParagraphTexts(dynamic doc)
    {
        var result = new List<string>();
        var count = (int)doc.Paragraphs.Count;
        for (var i = 1; i <= count; i++)
        {
            dynamic paragraph = doc.Paragraphs[i];
            result.Add(((string)paragraph.Range.Text).TrimEnd('\r', '\a', '\x07'));
        }
        return result;
    }

    private static List<string> ParagraphTexts(EngineTestFixture engine, string path)
        => EngineDocBuilder.Inspect(engine.Host, path, doc => ReadParagraphTexts(doc));

    private static string PackageText(string docx, Func<string, bool> predicate)
    {
        using var archive = ZipFile.OpenRead(docx);
        var parts = new List<string>();
        foreach (var entry in archive.Entries.Where(e => predicate(e.FullName)))
        {
            using var reader = new StreamReader(entry.Open());
            parts.Add(Regex.Replace(reader.ReadToEnd(), "<[^>]+>", string.Empty));
        }
        return string.Concat(parts);
    }

    [Fact]
    public async Task Cleanup_RemovesEmptyParagraphsTrimsEdgesAndCollapsesSpaces()
    {
        if (!engine.Available) return;

        using var folder = new TempFolder().Create();
        var path = Path.Combine(folder.FullPath, "cleanup.docx");
        EngineDocBuilder.Build(engine.Host, path, doc =>
        {
            doc.Content.Text = "第一段。\r\r  第二段首尾空格   \r第三段  有  多余  空格。\r";
        });
        M3Samples.Capture("01_cleanup_before.docx", path);

        var result = await ((IFileProcessor)engine.Cleanup).ExecuteAsync(new CleanupOptions(), Context(path), CancellationToken.None);

        Assert.True(result.IsSuccess, result.Message);
        M3Samples.Capture("01_cleanup_after.docx", path);
        Assert.Equal(["第一段。", "第二段首尾空格", "第三段 有 多余 空格。"], ParagraphTexts(engine, path));
    }

    [Fact]
    public async Task Cleanup_CanLimitToNonTableAndSkipHeadings()
    {
        if (!engine.Available) return;

        using var folder = new TempFolder().Create();
        var path = Path.Combine(folder.FullPath, "scope.docx");
        EngineDocBuilder.Build(engine.Host, path, doc =>
        {
            doc.Content.Text = "  标题  \r正文  有  空格。\r";
            dynamic first = doc.Paragraphs[1];
            first.OutlineLevel = 1;                      // wdOutlineLevel1：标题段落
            dynamic table = doc.Tables.Add(doc.Range(0, 0), 1, 1);
            table.Cell(1, 1).Range.Text = "  表格  内容  ";
        });

        var result = await ((IFileProcessor)engine.Cleanup).ExecuteAsync(
            new CleanupOptions
            {
                IncludeTables = false,
                SkipHeadingStyles = true,
            },
            Context(path), CancellationToken.None);

        Assert.True(result.IsSuccess, result.Message);
        var texts = ParagraphTexts(engine, path);
        Assert.Contains(texts, t => t.Contains("标题"));
        Assert.Contains(texts, t => t.Contains("正文 有 空格。"));
        Assert.Contains(texts, t => t.Contains("表格  内容"));
        Assert.Contains(texts, t => t.StartsWith("  标题"));
        Assert.Contains(texts, t => t.StartsWith("  表格  内容" ) || t.Contains("  表格  内容"));
    }

    [Fact]
    public async Task Cleanup_KeepsFloatingShapesAndTheirParagraphs()
    {
        if (!engine.Available) return;

        using var folder = new TempFolder().Create();
        var path = RepoFixtures.Copy("group.docx", folder.Folder("src"));
        var before = EngineDocBuilder.Inspect(engine.Host, path, doc => (int)doc.Shapes.Count);

        var result = await ((IFileProcessor)engine.Cleanup).ExecuteAsync(new CleanupOptions(), Context(path), CancellationToken.None);

        Assert.True(result.IsSuccess, result.Message);
        Assert.Equal(before, EngineDocBuilder.Inspect(engine.Host, path, doc => (int)doc.Shapes.Count));
        Assert.Contains("ALPHA_GROUP_TOKEN", PackageText(path, n => n.Equals("word/document.xml", StringComparison.OrdinalIgnoreCase)));
        Assert.Contains("ALPHA_CANVAS_TOKEN", PackageText(path, n => n.Equals("word/document.xml", StringComparison.OrdinalIgnoreCase)));
    }

    [Fact]
    public async Task Cleanup_KeepsInlineImagesPageBreaksAndSectionBreaks()
    {
        if (!engine.Available) return;

        using var folder = new TempFolder().Create();
        var path = Path.Combine(folder.FullPath, "protected.docx");
        var png = Path.Combine(folder.FullPath, "dot.png");
        File.WriteAllBytes(png, EngineDocBuilder.OnePixelPng());

        EngineDocBuilder.Build(engine.Host, path, doc =>
        {
            doc.Content.Text = "第一段。\r\r  第二段首尾空格   \r第三段  有  多余  空格。\r";
            dynamic range = doc.Content;
            range.Collapse(0);
            range.InsertAfter("图片段：");
            range = doc.Content;
            range.Collapse(0);
            doc.InlineShapes.AddPicture(png, false, true, range);
            range = doc.Content;
            range.Collapse(0);
            range.InsertAfter("\r图片后段落。");
            range = doc.Content;
            range.Collapse(0);
            range.InsertBreak(7);                    // wdPageBreak
            range = doc.Content;
            range.Collapse(0);
            range.InsertAfter("分页后段落。");
            range = doc.Content;
            range.Collapse(0);
            range.InsertBreak(2);                    // wdSectionBreakNextPage
            range = doc.Content;
            range.Collapse(0);
            range.InsertAfter("分节后段落。");
        });

        var result = await ((IFileProcessor)engine.Cleanup).ExecuteAsync(new CleanupOptions(), Context(path), CancellationToken.None);

        var info = EngineDocBuilder.Inspect(engine.Host, path, doc => new Snapshot(
            (int)doc.Sections.Count,
            (int)doc.InlineShapes.Count,
            (List<string>)ReadParagraphTexts(doc)));
        Assert.True(result.IsSuccess, result.Message);
        Assert.Equal(2, info.Sections);
        Assert.Equal(1, info.InlineShapes);
        Assert.Contains("第二段首尾空格", info.Paragraphs);
        Assert.Contains("第三段 有 多余 空格。", info.Paragraphs);
        Assert.DoesNotContain(info.Paragraphs, t => t.Length == 0);    // 分页/分节段落只有控制字符，不能当空段落删掉
        Assert.Contains(info.Paragraphs, t => t.Contains("分页后段落。"));
        Assert.Contains(info.Paragraphs, t => t.Contains("分节后段落。"));
        Assert.Contains("<w:br w:type=\"page\"/>", PackageXml(path, n => n.Equals("word/document.xml", StringComparison.OrdinalIgnoreCase)));
    }

    private sealed record Snapshot(int Sections, int InlineShapes, List<string> Paragraphs);

    private static string PackageXml(string docx, Func<string, bool> predicate)
    {
        using var archive = ZipFile.OpenRead(docx);
        var parts = new List<string>();
        foreach (var entry in archive.Entries.Where(e => predicate(e.FullName)))
        {
            using var reader = new StreamReader(entry.Open());
            parts.Add(reader.ReadToEnd());
        }
        return string.Concat(parts);
    }
}
