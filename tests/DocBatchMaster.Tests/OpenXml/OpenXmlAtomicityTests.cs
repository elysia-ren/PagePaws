using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocumentFormat.OpenXml.Wordprocessing;
using DocBatchMaster.Core;
using DocBatchMaster.Core.Interfaces;
using DocBatchMaster.Engines.Processors.OpenXml;
using DocBatchMaster.Tests.Support;

namespace DocBatchMaster.Tests.OpenXml;

/// <summary>OpenXML 编辑必须做到失败/取消不落盘（OpenSettings.AutoSave=false 的回归测试）。</summary>
public sealed class OpenXmlAtomicityTests
{
    private static string MakeDocx(TempFolder folder)
    {
        var path = Path.Combine(folder.FullPath, "atomic.docx");
        OpenXmlTestDocs.Create(path, d => OpenXmlTestDocs.AddParagraph(d, "ALPHA_TOKEN 原始内容"));
        return path;
    }

    [Fact]
    public void ValidationFailureLeavesOriginalFileUnchanged()
    {
        using var folder = new TempFolder().Create();
        var path = MakeDocx(folder);
        var before = File.ReadAllBytes(path);

        var result = OpenXmlSupport.Edit(path, document =>
        {
            // 把 Text 直接挂在 Body 下：明显不符合 WordprocessingML 架构，校验必然失败。
            document.MainDocumentPart!.Document!.Body!.Append(new Text("invalid"));
            return (ProcessResult.Ok("modified"), true);
        }, CancellationToken.None);

        Assert.False(result.IsSuccess);
        Assert.Contains("未通过 OpenXML 校验", result.Message);
        Assert.Equal(before, File.ReadAllBytes(path));
    }

    [Fact]
    public void CancellationAfterInMemoryModificationLeavesOriginalFileUnchanged()
    {
        using var folder = new TempFolder().Create();
        var path = MakeDocx(folder);
        var before = File.ReadAllBytes(path);
        using var cts = new CancellationTokenSource();

        Assert.Throws<OperationCanceledException>(() => OpenXmlSupport.Edit(path, document =>
        {
            var body = document.MainDocumentPart!.Document!.Body!;
            body.Append(new Paragraph(new Run(new Text("partial"))));
            cts.Cancel();
            return (ProcessResult.Ok("modified"), true);
        }, cts.Token));

        Assert.Equal(before, File.ReadAllBytes(path));
    }

    [Fact]
    public void NoOpEditLeavesNoSnapshotOrTempFiles()
    {
        using var folder = new TempFolder().Create();
        var path = MakeDocx(folder);
        var before = File.ReadAllBytes(path);

        var result = OpenXmlSupport.Edit(path, _ => (ProcessResult.Ok("未改动"), false),
            OpenXmlValidationScope.MainDocument, CancellationToken.None);

        Assert.True(result.IsSuccess, result.Message);
        Assert.Equal(before, File.ReadAllBytes(path));
        Assert.DoesNotContain(Directory.EnumerateFiles(folder.FullPath), f => f.EndsWith(".tmp", StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public async Task WpsLikeHistoricalStylesErrorDoesNotBlockMainDocumentReplace()
    {
        using var folder = new TempFolder().Create();
        var path = MakeDocx(folder);
        using (var document = WordprocessingDocument.Open(path, true, new OpenSettings { AutoSave = false }))
        {
            var styles = document.MainDocumentPart!.AddNewPart<StyleDefinitionsPart>();
            styles.FeedData(new MemoryStream(Encoding.UTF8.GetBytes(
                "<w:styles xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:unknownHistoricalElement/></w:styles>")));
            document.Save();
        }

        using (var document = WordprocessingDocument.Open(path, false))
            Assert.NotEmpty(new OpenXmlValidator(FileFormatVersions.Office2019).Validate(document));

        var result = await ((IFileProcessor)new OpenXmlFastReplaceProcessor()).ExecuteAsync(
            new OpenXmlReplaceOptions { FindText = "ALPHA", ReplaceText = "BETA" },
            new FileContext
            {
                OriginalPath = path,
                WorkingPath = path,
                OutputDirectory = folder.FullPath,
            },
            CancellationToken.None);

        Assert.True(result.IsSuccess, result.Message);
        Assert.Equal("BETA_TOKEN 原始内容", OpenXmlTestDocs.BodyText(path));
    }

    [Fact]
    public void FailureAfterTempFileSaveLeavesOriginalAndNoTempFile()
    {
        using var folder = new TempFolder().Create();
        var path = MakeDocx(folder);
        var before = File.ReadAllBytes(path);

        var result = OpenXmlSupport.Edit(path, document =>
        {
            var body = document.MainDocumentPart!.Document!.Body!;
            body.Append(new Paragraph(new Run(new Text("partial"))));
            return (ProcessResult.Ok("modified"), true);
        }, OpenXmlValidationScope.MainDocument, CancellationToken.None, _ => throw new IOException("simulated commit failure"));

        Assert.False(result.IsSuccess);
        Assert.Contains("原文件保持不变", result.Message);
        Assert.Equal(before, File.ReadAllBytes(path));
        Assert.DoesNotContain(Directory.EnumerateFiles(folder.FullPath), f => f.EndsWith(".tmp", StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public void CancellationAfterTempFileIsSavedLeavesOriginalAndNoTempOrBaselineFiles()
    {
        using var folder = new TempFolder().Create();
        var path = MakeDocx(folder);
        var before = File.ReadAllBytes(path);
        using var cts = new CancellationTokenSource();

        Assert.Throws<OperationCanceledException>(() => OpenXmlSupport.Edit(
            path,
            document =>
            {
                document.MainDocumentPart!.Document!.Body!.Append(new Paragraph(new Run(new Text("partial"))));
                return (ProcessResult.Ok("modified"), true);
            },
            OpenXmlValidationScope.MainDocument,
            cts.Token,
            _ => cts.Cancel()));

        Assert.Equal(before, File.ReadAllBytes(path));
        Assert.DoesNotContain(
            Directory.EnumerateFiles(folder.FullPath),
            f => f.EndsWith(".tmp", StringComparison.OrdinalIgnoreCase) || f.Contains(".baseline.", StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public void CancellationBeforeSaveLeavesOriginalAndNoTempOrBaselineFiles()
    {
        using var folder = new TempFolder().Create();
        var path = MakeDocx(folder);
        var before = File.ReadAllBytes(path);
        using var cts = new CancellationTokenSource();

        Assert.Throws<OperationCanceledException>(() => OpenXmlSupport.Edit(path, document =>
        {
            document.MainDocumentPart!.Document!.Body!.Append(new Paragraph(new Run(new Text("partial"))));
            cts.Cancel();
            return (ProcessResult.Ok("modified"), true);
        }, OpenXmlValidationScope.MainDocument, cts.Token));

        Assert.Equal(before, File.ReadAllBytes(path));
        Assert.DoesNotContain(
            Directory.EnumerateFiles(folder.FullPath),
            f => f.EndsWith(".tmp", StringComparison.OrdinalIgnoreCase) || f.Contains(".baseline.", StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public void ReadOnlyWorkingCopyFailsSafelyWithoutChangingTheFile()
    {
        using var folder = new TempFolder().Create();
        var path = MakeDocx(folder);
        File.SetAttributes(path, File.GetAttributes(path) | FileAttributes.ReadOnly);
        try
        {
            var before = File.ReadAllBytes(path);
            var result = OpenXmlSupport.Edit(path, document =>
            {
                var body = document.MainDocumentPart!.Document!.Body!;
                foreach (var text in body.Descendants<Text>())
                    if (text.Text == "ALPHA_TOKEN") text.Text = "BETA_TOKEN";
                return (ProcessResult.Ok("modified"), true);
            }, OpenXmlValidationScope.MainDocument, CancellationToken.None);

            // 目标文件只读时不能静默改掉用户属性：明确失败，原文件保持不变，也不留临时文件
            Assert.False(result.IsSuccess);
            Assert.Contains("原文件保持不变", result.Message);
            Assert.Equal(before, File.ReadAllBytes(path));
            Assert.DoesNotContain(Directory.EnumerateFiles(folder.FullPath), f => f.EndsWith(".tmp", StringComparison.OrdinalIgnoreCase));
        }
        finally
        {
            File.SetAttributes(path, File.GetAttributes(path) & ~FileAttributes.ReadOnly);
        }
    }

    [Fact]
    public async Task RealWpsDocumentWithHistoricalDocumentAndStyleErrorsCanStillBeReplaced()
    {
        using var folder = new TempFolder().Create();
        var path = RepoFixtures.Copy("group_wps.docx", folder.FullPath);
        using (var document = WordprocessingDocument.Open(path, false))
        {
            var errors = new OpenXmlValidator(FileFormatVersions.Office2019).Validate(document).ToList();
            Assert.NotEmpty(errors);
            Assert.Contains(errors, e => (e.Part?.Uri.ToString() ?? string.Empty).Contains("/word/document.xml", StringComparison.OrdinalIgnoreCase));
            Assert.Contains(errors, e => (e.Part?.Uri.ToString() ?? string.Empty).Contains("/word/styles.xml", StringComparison.OrdinalIgnoreCase));
        }

        var result = await ((IFileProcessor)new OpenXmlFastReplaceProcessor()).ExecuteAsync(
            new OpenXmlReplaceOptions { FindText = "ALPHA_GROUP_TOKEN", ReplaceText = "BETA_GROUP_TOKEN" },
            new FileContext
            {
                OriginalPath = path,
                WorkingPath = path,
                OutputDirectory = folder.FullPath,
            },
            CancellationToken.None);

        Assert.True(result.IsSuccess, result.Message);
        Assert.Contains("BETA_GROUP_TOKEN", OpenXmlTestDocs.BodyText(path));
    }

    [Fact]
    public void NewErrorInPreviouslyCleanPartIsDetected()
    {
        using var folder = new TempFolder().Create();
        var path = MakeDocx(folder);
        var before = File.ReadAllBytes(path);

        var result = OpenXmlSupport.Edit(path, document =>
        {
            var styles = document.MainDocumentPart!.AddNewPart<StyleDefinitionsPart>();
            styles.FeedData(new MemoryStream(Encoding.UTF8.GetBytes(
                "<w:styles xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\"><w:uncalledNewError/></w:styles>")));
            return (ProcessResult.Ok("modified"), true);
        }, OpenXmlValidationScope.MainDocument, CancellationToken.None);

        Assert.False(result.IsSuccess);
        Assert.Contains("未通过 OpenXML 校验", result.Message);
        Assert.Contains("新增", result.Message);
        Assert.Equal(before, File.ReadAllBytes(path));
        Assert.DoesNotContain(Directory.EnumerateFiles(folder.FullPath), f => f.EndsWith(".tmp", StringComparison.OrdinalIgnoreCase));
    }
}
