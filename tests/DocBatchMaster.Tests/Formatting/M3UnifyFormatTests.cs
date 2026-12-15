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
}
