using System.Security.Cryptography;
using DocBatchMaster.Core;
using DocBatchMaster.Core.Interfaces;
using DocBatchMaster.Engines.Processors.Formatting;
using DocBatchMaster.Tests.Engines;
using DocBatchMaster.Tests.Support;

namespace DocBatchMaster.Tests.Formatting;

[Collection("Engine")]
public sealed class M3UnifyFormatTests(EngineTestFixture engine)
{
    private sealed record ParagraphInfo(
        string Text, string FarEast, string Ascii, double Size,
        double UnitIndent, double FirstIndent, int SpacingRule, double Spacing);

    private static FileContext Context(string workingPath) => new()
    {
        OriginalPath = workingPath,
        WorkingPath = workingPath,
        OutputDirectory = Path.GetDirectoryName(workingPath)!,
    };

    private static string Sha256(string path) => Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path)));

    private static List<ParagraphInfo> ReadParagraphs(EngineTestFixture engine, string path)
        => EngineDocBuilder.Inspect(engine.Host, path, doc =>
        {
            var result = new List<ParagraphInfo>();
            var count = (int)doc.Paragraphs.Count;
            for (var i = 1; i <= count; i++)
            {
                dynamic paragraph = doc.Paragraphs[i];
                dynamic range = paragraph.Range;
                dynamic font = range.Font;
                dynamic format = range.ParagraphFormat;
                result.Add(new ParagraphInfo(
                    ((string)range.Text).TrimEnd('\r', '\a', '\x07'),
                    (string)font.NameFarEast,
                    (string)font.NameAscii,
                    Convert.ToDouble(font.Size),
                    Convert.ToDouble(format.CharacterUnitFirstLineIndent),
                    Convert.ToDouble(format.FirstLineIndent),
                    Convert.ToInt32(format.LineSpacingRule),
                    Convert.ToDouble(format.LineSpacing)));
            }
            return result;
        });

    private static string BuildSample(EngineTestFixture engine, TempFolder folder)
    {
        var path = Path.Combine(folder.FullPath, "format.docx");
        EngineDocBuilder.Build(engine.Host, path, doc =>
        {
            doc.Content.Text = "正文第一段。\r标题段落\r正文第二段。";
            dynamic heading = doc.Paragraphs[2];
            heading.Style = -2;                      // wdStyleHeading1
            heading.Range.Font.NameFarEast = "黑体";
            heading.Range.Font.Size = 16;
        });
        return path;
    }

    [Fact]
    public async Task UnifyFormat_AppliesFontsIndentAndLineSpacingAndSkipsHeadingsByDefault()
    {
        if (!engine.Available) return;

        using var folder = new TempFolder().Create();
        var path = BuildSample(engine, folder);
        M3Samples.Capture("02_unify_format_before.docx", path);

        var result = await ((IFileProcessor)engine.UnifyFormat).ExecuteAsync(new UnifyFormatOptions(), Context(path), CancellationToken.None);

        Assert.True(result.IsSuccess, result.Message);
        M3Samples.Capture("02_unify_format_after.docx", path);
        Assert.Contains("跳过 1 个标题段落", result.Message);

        var paragraphs = ReadParagraphs(engine, path);
        Assert.Equal(3, paragraphs.Count);

        foreach (var body in new[] { paragraphs[0], paragraphs[2] })
        {
            Assert.Equal("宋体", body.FarEast);
            Assert.Equal("Times New Roman", body.Ascii);
            Assert.Equal(12, body.Size, 2);
            Assert.Equal(2, body.UnitIndent, 2);
            Assert.True(body.FirstIndent > 0, "首行缩进应折算为磅值");
            Assert.Equal(1, body.SpacingRule);       // wdLineSpace1pt5
        }

        var heading = paragraphs[1];
        Assert.Equal("标题段落", heading.Text);
        Assert.Equal("黑体", heading.FarEast);
        Assert.Equal(16, heading.Size, 2);
        Assert.NotEqual(2, heading.UnitIndent, 2);
        Assert.NotEqual(1, heading.SpacingRule);
    }

    [Fact]
    public async Task UnifyFormat_SecondRunIsIdempotentAndDoesNotRewriteTheFile()
    {
        if (!engine.Available) return;

        using var folder = new TempFolder().Create();
        var path = BuildSample(engine, folder);
        var processor = (IFileProcessor)engine.UnifyFormat;
        var first = await processor.ExecuteAsync(new UnifyFormatOptions(), Context(path), CancellationToken.None);
        Assert.True(first.IsSuccess, first.Message);

        var before = Sha256(path);
        var second = await processor.ExecuteAsync(new UnifyFormatOptions(), Context(path), CancellationToken.None);

        Assert.True(second.IsSuccess, second.Message);
        Assert.Contains("符合要求", second.Message);
        Assert.Equal(before, Sha256(path));
    }

    [Fact]
    public async Task UnifyFormat_IncludesHeadingsWhenSkipIsTurnedOff()
    {
        if (!engine.Available) return;

        using var folder = new TempFolder().Create();
        var path = BuildSample(engine, folder);

        var result = await ((IFileProcessor)engine.UnifyFormat).ExecuteAsync(
            new UnifyFormatOptions { SkipHeadingStyles = false }, Context(path), CancellationToken.None);

        Assert.True(result.IsSuccess, result.Message);
        Assert.DoesNotContain("跳过", result.Message);
        var heading = ReadParagraphs(engine, path)[1];
        Assert.Equal("宋体", heading.FarEast);
        Assert.Equal(12, heading.Size, 2);
        Assert.Equal(2, heading.UnitIndent, 2);
        Assert.Equal(1, heading.SpacingRule);
    }

    [Fact]
    public async Task UnifyFormat_ProcessesHeadingWhenOnlyTheHeadingNeedsChange()
    {
        if (!engine.Available) return;

        using var folder = new TempFolder().Create();
        var path = BuildSample(engine, folder);
        var processor = (IFileProcessor)engine.UnifyFormat;
        // 第一遍让正文符合默认目标格式（标题被跳过）
        var first = await processor.ExecuteAsync(new UnifyFormatOptions(), Context(path), CancellationToken.None);
        Assert.True(first.IsSuccess, first.Message);
        var headingBefore = ReadParagraphs(engine, path)[1];
        Assert.NotEqual("宋体", headingBefore.FarEast);

        // 第二遍：正文已经符合，只有标题不符合；关闭“跳过标题”后必须处理标题，不能报“已符合要求”。
        var second = await processor.ExecuteAsync(
            new UnifyFormatOptions { SkipHeadingStyles = false }, Context(path), CancellationToken.None);

        Assert.True(second.IsSuccess, second.Message);
        Assert.DoesNotContain("文件未改动", second.Message);
        var headingAfter = ReadParagraphs(engine, path)[1];
        Assert.Equal("宋体", headingAfter.FarEast);
        Assert.Equal(12, headingAfter.Size, 2);
    }

    [Fact]
    public async Task UnifyFormat_KeepsEveryRunOfAMixedFormattingHeadingIntact()
    {
        if (!engine.Available) return;

        using var folder = new TempFolder().Create();
        var path = Path.Combine(folder.FullPath, "mixed-heading.docx");
        EngineDocBuilder.Build(engine.Host, path, doc =>
        {
            doc.Content.Text = "正文段落。\r1 混合标题 结束\r正文第二段。";
            dynamic heading = doc.Paragraphs[2];
            heading.Style = -2;                      // wdStyleHeading1
            dynamic range = heading.Range;
            // 标题拆成三个格式不同的 Run：编号黑体16、中间默认、结尾楷体14
            dynamic first = range.Duplicate;
            first.Start = range.Start; first.End = range.Start + 2;
            first.Font.NameFarEast = "黑体"; first.Font.Size = 16;
            dynamic third = range.Duplicate;
            third.Start = range.End - 3; third.End = range.End - 1;
            third.Font.NameFarEast = "楷体"; third.Font.Size = 14;
        });
        var before = ReadRunFormats(engine, path, paragraphIndex: 1);
        Assert.True(before.Select(r => (r.FarEast, r.Size)).Distinct().Count() >= 2);

        var result = await ((IFileProcessor)engine.UnifyFormat).ExecuteAsync(
            new UnifyFormatOptions(), Context(path), CancellationToken.None);

        Assert.True(result.IsSuccess, result.Message);
        var after = ReadRunFormats(engine, path, paragraphIndex: 1);
        Assert.Equal(before, after);
    }

    [Fact]
    public async Task UnifyFormat_DoesNotTouchTableCellsEvenWhenTheyUseHeadingStyleAndHeadingsAreProcessed()
    {
        if (!engine.Available) return;

        using var folder = new TempFolder().Create();
        var path = Path.Combine(folder.FullPath, "table-heading.docx");
        EngineDocBuilder.Build(engine.Host, path, doc =>
        {
            doc.Content.Text = "正文段落。\r";
            dynamic tables = doc.Tables;
            dynamic table = doc.Tables.Add(doc.Paragraphs[doc.Paragraphs.Count].Range, 2, 2);
            table.Cell(1, 1).Range.Text = "表格里的标题";
            dynamic cellParagraph = table.Cell(1, 1).Range.Paragraphs[1];
            cellParagraph.Style = -2;                     // wdStyleHeading1：表格单元格里的标题级段落
            table.Cell(2, 1).Range.Text = "表格正文";
        });
        var tableBefore = ReadTableCellFormats(engine, path);

        var result = await ((IFileProcessor)engine.UnifyFormat).ExecuteAsync(
            new UnifyFormatOptions { ApplyToTables = false, SkipHeadingStyles = false },
            Context(path), CancellationToken.None);

        Assert.True(result.IsSuccess, result.Message);
        var tableAfter = ReadTableCellFormats(engine, path);
        Assert.Equal(tableBefore, tableAfter);              // 表格内容完全不变
        var body = ReadParagraphs(engine, path)[0];
        Assert.Equal("宋体", body.FarEast);                 // 表格外的正文照常处理
    }

    private static List<RunFormat> ReadTableCellFormats(EngineTestFixture engine, string path)
        => EngineDocBuilder.Inspect(engine.Host, path, doc =>
        {
            var result = new List<RunFormat>();
            dynamic tables = doc.Tables;
            for (var t = 1; t <= (int)tables.Count; t++)
            {
                dynamic table = tables[t];
                for (var r = 1; r <= (int)table.Rows.Count; r++)
                for (var c = 1; c <= (int)table.Columns.Count; c++)
                {
                    dynamic range = table.Cell(r, c).Range;
                    dynamic font = range.Font;
                    result.Add(new RunFormat((string)range.Text, (string)font.NameFarEast, Convert.ToDouble(font.Size)));
                }
            }
            return result;
        });

    private sealed record RunFormat(string Text, string FarEast, double Size);

    private static List<RunFormat> ReadRunFormats(EngineTestFixture engine, string path, int paragraphIndex)
        => EngineDocBuilder.Inspect(engine.Host, path, doc =>
        {
            var result = new List<RunFormat>();
            // Range.Runs 在旧互操作类型里不存在，用 Range.Words 逐词读取格式（老版本 Word/WPS 都支持）
            dynamic words = doc.Paragraphs[paragraphIndex + 1].Range.Words;
            for (var i = 1; i <= (int)words.Count; i++)
            {
                dynamic word = words[i];
                dynamic font = word.Font;
                result.Add(new RunFormat((string)word.Text, (string)font.NameFarEast, Convert.ToDouble(font.Size)));
            }
            return result;
        });
}
