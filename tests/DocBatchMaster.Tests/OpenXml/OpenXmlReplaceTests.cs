using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using DocBatchMaster.Core;
using DocBatchMaster.Core.Interfaces;
using DocBatchMaster.Engines.Processors.OpenXml;
using DocBatchMaster.Tests.Support;

namespace DocBatchMaster.Tests.OpenXml;

public sealed class OpenXmlReplaceTests
{
    private static readonly OpenXmlFastReplaceProcessor Processor = new();

    private static FileContext Context(string workingPath) => new()
    {
        OriginalPath = workingPath,
        WorkingPath = workingPath,
        OutputDirectory = Path.GetDirectoryName(workingPath)!,
    };

    private static async Task<ProcessResult> Run(
        string path, string find, string replace, bool matchCase = false, bool wholeWord = false)
    {
        var options = new OpenXmlReplaceOptions
        {
            FindText = find,
            ReplaceText = replace,
            MatchCase = matchCase,
            MatchWholeWord = wholeWord,
        };
        return await ((IFileProcessor)Processor).ExecuteAsync(options, Context(path), CancellationToken.None);
    }

    private static string TempDocx(TempFolder folder, string name = "test.docx")
        => Path.Combine(folder.FullPath, name);

    [Fact]
    public async Task ReplacesTextInASingleRun()
    {
        using var folder = new TempFolder().Create();
        var path = TempDocx(folder);
        OpenXmlTestDocs.Create(path, d => OpenXmlTestDocs.AddParagraph(d, "Hello ALPHA world."));

        var result = await Run(path, "ALPHA", "BETA");

        Assert.True(result.IsSuccess, result.Message);
        Assert.Contains("已替换", result.Message);
        Assert.Equal("Hello BETA world.", OpenXmlTestDocs.BodyText(path));
    }

    [Fact]
    public async Task ReplacesTextSplitAcrossTwoRuns()
    {
        using var folder = new TempFolder().Create();
        var path = TempDocx(folder);
        OpenXmlTestDocs.Create(path, d => OpenXmlTestDocs.AddParagraph(d, "pre AL", "PHA post"));

        var result = await Run(path, "ALPHA", "BETA");

        Assert.True(result.IsSuccess, result.Message);
        Assert.Equal("pre BETA post", OpenXmlTestDocs.BodyText(path));
        Assert.Equal(["pre BETA", " post"], OpenXmlTestDocs.RunTexts(path));
    }

    [Fact]
    public async Task DoesNotMatchAcrossTabOrBreakNodes()
    {
        using var folder = new TempFolder().Create();
        var path = TempDocx(folder);
        OpenXmlTestDocs.Create(path, d =>
        {
            var body = d.MainDocumentPart!.Document!.Body!;
            body.Append(new Paragraph(
                new Run(new Text("AL")),
                new Run(new TabChar()),
                new Run(new Text("PHA"))));
            body.Append(new Paragraph(
                new Run(new Text("AL")),
                new Run(new Break()),
                new Run(new Text("PHA"))));
            // 同一段里制表符两侧仍是两个独立段落：只替换真正的连续 token
            body.Append(new Paragraph(new Run(new Text("OK")), new Run(new Text("AY"))));
        });
        var before = File.ReadAllBytes(path);

        var result = await Run(path, "ALPHA", "BETA");

        Assert.True(result.IsSuccess, result.Message);
        Assert.Contains("未找到", result.Message);
        Assert.Equal(before, File.ReadAllBytes(path));
        using var document = WordprocessingDocument.Open(path, false);
        var paragraphs = document.MainDocumentPart!.Document!.Body!.Elements<Paragraph>().ToList();
        Assert.Single(paragraphs[0].Descendants<TabChar>());
        Assert.Single(paragraphs[1].Descendants<Break>());
        Assert.Equal("ALPHA", paragraphs[0].InnerText);
    }

    [Fact]
    public async Task RejectsControlCharactersInReplacementText()
    {
        using var folder = new TempFolder().Create();
        var path = TempDocx(folder);
        OpenXmlTestDocs.Create(path, d => OpenXmlTestDocs.AddParagraph(d, "ALPHA"));
        var before = File.ReadAllBytes(path);

        var result = await Run(path, "ALPHA", "A\tB");

        Assert.True(result.IsSuccess, result.Message);
        Assert.Contains("未找到", result.Message);
        Assert.Equal(before, File.ReadAllBytes(path));
    }

    [Fact]
    public async Task ReplacesTextSplitAcrossThreeRunsAndKeepsSuffixInLastRun()
    {
        using var folder = new TempFolder().Create();
        var path = TempDocx(folder);
        OpenXmlTestDocs.Create(path, d => OpenXmlTestDocs.AddParagraph(d, "AL", "P", "HA-tail"));

        var result = await Run(path, "ALPHA", "XYZ");

        Assert.True(result.IsSuccess, result.Message);
        Assert.Equal(["XYZ", "", "-tail"], OpenXmlTestDocs.RunTexts(path));
        Assert.Equal("XYZ-tail", OpenXmlTestDocs.BodyText(path));
    }

    [Fact]
    public async Task ReplacesMultipleMatchesInOneParagraphAndAcrossRuns()
    {
        using var folder = new TempFolder().Create();
        var path = TempDocx(folder);
        OpenXmlTestDocs.Create(path, d => OpenXmlTestDocs.AddParagraph(d, "A1", "A1", "A1"));

        var result = await Run(path, "A1", "LONG");

        Assert.True(result.IsSuccess, result.Message);
        Assert.Equal("LONGLONGLONG", OpenXmlTestDocs.BodyText(path));
    }

    [Fact]
    public async Task HandlesSeveralMatchesWhereEarlierReplacementChangesLength()
    {
        using var folder = new TempFolder().Create();
        var path = TempDocx(folder);
        OpenXmlTestDocs.Create(path, d => OpenXmlTestDocs.AddParagraph(d, "foo bar foo baz foo"));

        var result = await Run(path, "foo", "quux");

        Assert.True(result.IsSuccess, result.Message);
        Assert.Equal("quux bar quux baz quux", OpenXmlTestDocs.BodyText(path));
    }

    [Fact]
    public async Task MatchCaseTrueOnlyMatchesExactCase()
    {
        using var folder = new TempFolder().Create();
        var path = TempDocx(folder);
        OpenXmlTestDocs.Create(path, d => OpenXmlTestDocs.AddParagraph(d, "alpha ALPHA Alpha"));

        var result = await Run(path, "ALPHA", "X", matchCase: true);

        Assert.True(result.IsSuccess, result.Message);
        Assert.Equal("alpha X Alpha", OpenXmlTestDocs.BodyText(path));
    }

    [Fact]
    public async Task MatchCaseFalseIgnoresCase()
    {
        using var folder = new TempFolder().Create();
        var path = TempDocx(folder);
        OpenXmlTestDocs.Create(path, d => OpenXmlTestDocs.AddParagraph(d, "alpha ALPHA Alpha"));

        var result = await Run(path, "ALPHA", "X", matchCase: false);

        Assert.True(result.IsSuccess, result.Message);
        Assert.Equal("X X X", OpenXmlTestDocs.BodyText(path));
    }

    [Fact]
    public async Task MatchWholeWordDoesNotReplaceInsideAWord()
    {
        using var folder = new TempFolder().Create();
        var path = TempDocx(folder);
        OpenXmlTestDocs.Create(path, d => OpenXmlTestDocs.AddParagraph(d, "cat concatenate cat_dog cat."));

        var result = await Run(path, "cat", "dog", wholeWord: true);

        Assert.True(result.IsSuccess, result.Message);
        Assert.Equal("dog concatenate cat_dog dog.", OpenXmlTestDocs.BodyText(path));
    }

    [Fact]
    public async Task ReplacesMatchSpanningRunsWithEmptyReplacement()
    {
        using var folder = new TempFolder().Create();
        var path = TempDocx(folder);
        OpenXmlTestDocs.Create(path, d => OpenXmlTestDocs.AddParagraph(d, "keep DEL", "ETE keep"));

        var result = await Run(path, "DELETE", "");

        Assert.True(result.IsSuccess, result.Message);
        Assert.Equal("keep  keep", OpenXmlTestDocs.BodyText(path));
    }

    [Fact]
    public async Task PreservesFormattingOfTheRunWhereTheMatchStarts()
    {
        using var folder = new TempFolder().Create();
        var path = TempDocx(folder);
        OpenXmlTestDocs.Create(path, d =>
        {
            var body = d.MainDocumentPart!.Document!.Body!;
            var first = new Run(new RunProperties(new Bold()), new Text("AL") { Space = SpaceProcessingModeValues.Preserve });
            var second = new Run(new Text("PHA") { Space = SpaceProcessingModeValues.Preserve });
            body.Append(new Paragraph(first, second));
        });

        var result = await Run(path, "ALPHA", "BETA");

        Assert.True(result.IsSuccess, result.Message);
        using var document = WordprocessingDocument.Open(path, false);
        var runs = document.MainDocumentPart!.Document!.Body!.Descendants<Run>().ToList();
        Assert.Equal("BETA", runs[0].InnerText);
        Assert.NotNull(runs[0].RunProperties?.GetFirstChild<Bold>());
        Assert.Equal(string.Empty, runs[1].InnerText);
    }

    [Fact]
    public async Task ReplacesTextInsideATableAndHyperlink()
    {
        using var folder = new TempFolder().Create();
        var path = TempDocx(folder);
        OpenXmlTestDocs.Create(path, d =>
        {
            var body = d.MainDocumentPart!.Document!.Body!;
            var table = new Table(
                new TableProperties(new TableWidth { Width = "0", Type = TableWidthUnitValues.Auto }),
                new TableGrid(new GridColumn { Width = "2400" }, new GridColumn { Width = "2400" }),
                new TableRow(
                    new TableCell(new Paragraph(new Run(new Text("CELL ALPHA")))),
                    new TableCell(new Paragraph(new Run(new Text("AL") { Space = SpaceProcessingModeValues.Preserve }), new Run(new Text("PHA"))))));
            body.Append(table);
            var link = new Hyperlink(
                new Run(new Text("LINK_AL") { Space = SpaceProcessingModeValues.Preserve }),
                new Run(new Text("PHA"))) { Anchor = "switch" };
            body.Append(new Paragraph(link));
        });

        var result = await Run(path, "ALPHA", "BETA");

        Assert.True(result.IsSuccess, result.Message);
        var text = OpenXmlTestDocs.BodyText(path);
        Assert.Contains("CELL BETA", text);
        Assert.Contains("LINK_BETA", text);
    }

    [Fact]
    public async Task DoesNotTouchHeadersFootnotesOrOtherParts()
    {
        using var folder = new TempFolder().Create();
        var path = TempDocx(folder);
        OpenXmlTestDocs.Create(path, d =>
        {
            OpenXmlTestDocs.AddParagraph(d, "BODY ALPHA");
            var headerPart = d.MainDocumentPart!.AddNewPart<HeaderPart>();
            headerPart.Header = new Header(new Paragraph(new Run(new Text("HEADER ALPHA"))));
            headerPart.Header.Save();
        });

        var result = await Run(path, "ALPHA", "BETA");

        Assert.True(result.IsSuccess, result.Message);
        Assert.Equal("BODY BETA", OpenXmlTestDocs.BodyText(path));
        using var document = WordprocessingDocument.Open(path, false);
        var header = document.MainDocumentPart!.HeaderParts.Single();
        Assert.Equal("HEADER ALPHA", header.Header!.InnerText);
    }

    [Fact]
    public async Task NoMatchReportsSuccessAndLeavesContentUnchanged()
    {
        using var folder = new TempFolder().Create();
        var path = TempDocx(folder);
        OpenXmlTestDocs.Create(path, d => OpenXmlTestDocs.AddParagraph(d, "nothing here"));

        var result = await Run(path, "ALPHA", "BETA");

        Assert.True(result.IsSuccess, result.Message);
        Assert.Contains("未找到", result.Message);
        Assert.Equal("nothing here", OpenXmlTestDocs.BodyText(path));
    }

    [Fact]
    public async Task EmptyFindTextFails()
    {
        using var folder = new TempFolder().Create();
        var path = TempDocx(folder);
        OpenXmlTestDocs.Create(path, d => OpenXmlTestDocs.AddParagraph(d, "x"));

        var result = await Run(path, "", "x");

        Assert.False(result.IsSuccess);
        Assert.Contains("查找内容不能为空", result.Message);
    }

    [Fact]
    public async Task PreservesLeadingAndTrailingSpacesInModifiedText()
    {
        using var folder = new TempFolder().Create();
        var path = TempDocx(folder);
        OpenXmlTestDocs.Create(path, d => OpenXmlTestDocs.AddParagraph(d, "ALPHA"));

        var result = await Run(path, "ALPHA", "  beta  ");

        Assert.True(result.IsSuccess, result.Message);
        Assert.Equal("  beta  ", OpenXmlTestDocs.BodyText(path));
        using var document = WordprocessingDocument.Open(path, false);
        var textNode = document.MainDocumentPart!.Document!.Body!.Descendants<Text>().First();
        Assert.Equal(SpaceProcessingModeValues.Preserve, textNode.Space?.Value);
    }

    [Fact]
    public async Task RejectsProtectedAndCorruptDocxWithAClearReason()
    {
        using var folder = new TempFolder().Create();
        var encrypted = RepoFixtures.Copy("encrypted.docx", folder.Folder("enc"));
        var corrupt = RepoFixtures.Copy("corrupt.docx", folder.Folder("bad"));

        var protectedResult = await Run(encrypted, "ALPHA", "BETA");
        Assert.False(protectedResult.IsSuccess);
        Assert.Contains("密码", protectedResult.Message);

        var corruptResult = await Run(corrupt, "ALPHA", "BETA");
        Assert.False(corruptResult.IsSuccess);
        Assert.Contains("损坏", corruptResult.Message);
    }

    [Fact]
    public async Task ValidDocumentPassesOpenXmlValidationAfterSave()
    {
        using var folder = new TempFolder().Create();
        var path = TempDocx(folder);
        OpenXmlTestDocs.Create(path, d => OpenXmlTestDocs.AddParagraph(d, "validate ALPHA"));

        var result = await Run(path, "ALPHA", "BETA");

        Assert.True(result.IsSuccess, result.Message);
        using var document = WordprocessingDocument.Open(path, false);
        var errors = new DocumentFormat.OpenXml.Validation.OpenXmlValidator().Validate(document).ToList();
        Assert.Empty(errors);
    }
}
