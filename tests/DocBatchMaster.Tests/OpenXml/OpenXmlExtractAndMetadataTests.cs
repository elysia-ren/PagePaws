using System.Text;
using System.IO.Compression;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using DocBatchMaster.Core;
using DocBatchMaster.Core.Interfaces;
using DocBatchMaster.Engines.Processors.OpenXml;
using DocBatchMaster.Tests.Support;

namespace DocBatchMaster.Tests.OpenXml;

public sealed class OpenXmlExtractAndMetadataTests
{
    private static readonly OpenXmlExtractImagesProcessor ExtractProcessor = new();
    private static readonly OpenXmlCleanMetadataProcessor CleanProcessor = new();

    private static FileContext Context(string workingPath) => new()
    {
        OriginalPath = workingPath,
        WorkingPath = workingPath,
        OutputDirectory = Path.GetDirectoryName(workingPath)!,
    };

    private static readonly byte[] PngBytes = EngineDocBuilder.OnePixelPng();
    private static readonly byte[] JpegBytes = [0xFF, 0xD8, 0xFF, 0xE0, 0x00, 0x10, 0x4A, 0x46, 0x49, 0x46, 0x00, 0x01, 0xFF, 0xD9];

    // ---------- 提取原图 ----------

    [Fact]
    public async Task ExtractImages_WritesOriginalImagesFolderAndManifest()
    {
        using var folder = new TempFolder().Create();
        var path = Path.Combine(folder.FullPath, "images.docx");
        OpenXmlTestDocs.Create(path, d =>
        {
            OpenXmlTestDocs.AddParagraph(d, "正文");
            var main = d.MainDocumentPart!;
            var png = main.AddImagePart(ImagePartType.Png);
            using (var stream = png.GetStream(FileMode.Create, FileAccess.Write)) stream.Write(PngBytes);
            var jpeg = main.AddImagePart(ImagePartType.Jpeg);
            using (var stream = jpeg.GetStream(FileMode.Create, FileAccess.Write)) stream.Write(JpegBytes);
        });

        var result = await ((IFileProcessor)ExtractProcessor).ExecuteAsync(
            new ExtractImagesOptions(), Context(path), CancellationToken.None);

        Assert.True(result.IsSuccess, result.Message);
        Assert.Contains("已提取 2 张图片", result.Message);
        var imageFolder = Path.Combine(folder.FullPath, "images_图片");
        var files = Directory.GetFiles(imageFolder);
        Assert.Contains(files, f => File.ReadAllBytes(f).SequenceEqual(PngBytes));
        Assert.Contains(files, f => File.ReadAllBytes(f).SequenceEqual(JpegBytes));

        var manifest = files.Single(f => Path.GetFileName(f) == "图片清单.csv");
        var bytes = File.ReadAllBytes(manifest);
        Assert.True(bytes.Length > 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF);
        var text = Encoding.UTF8.GetString(bytes, 3, bytes.Length - 3);
        var lines = text.Split("\r\n", StringSplitOptions.RemoveEmptyEntries);
        Assert.Equal(3, lines.Length);
        Assert.Contains("image/png", text);
        Assert.Contains("image/jpeg", text);
        Assert.Contains("images.docx", text);
    }

    [Fact]
    public async Task ExtractImages_DoesNotOverwriteExistingFilesOnSecondRun()
    {
        using var folder = new TempFolder().Create();
        var path = Path.Combine(folder.FullPath, "images.docx");
        OpenXmlTestDocs.Create(path, d =>
        {
            var png = d.MainDocumentPart!.AddImagePart(ImagePartType.Png);
            using var stream = png.GetStream(FileMode.Create, FileAccess.Write);
            stream.Write(PngBytes);
        });
        var processor = (IFileProcessor)ExtractProcessor;
        var first = await processor.ExecuteAsync(new ExtractImagesOptions(), Context(path), CancellationToken.None);
        Assert.True(first.IsSuccess, first.Message);
        var folderPath = Path.Combine(folder.FullPath, "images_图片");
        var firstFiles = Directory.GetFiles(folderPath).OrderBy(f => f).ToList();

        var second = await processor.ExecuteAsync(new ExtractImagesOptions(), Context(path), CancellationToken.None);

        Assert.True(second.IsSuccess, second.Message);
        var secondFiles = Directory.GetFiles(folderPath).OrderBy(f => f).ToList();
        Assert.Equal(firstFiles.Count * 2, secondFiles.Count);         // 图片和清单都另起一份
        Assert.Contains(secondFiles, f => Path.GetFileName(f).StartsWith("图片清单_2"));
        Assert.All(firstFiles, f => Assert.True(File.Exists(f)));
    }

    [Fact]
    public async Task ExtractImages_WithoutImagesSucceedsWithoutCreatingFolder()
    {
        using var folder = new TempFolder().Create();
        var path = Path.Combine(folder.FullPath, "plain.docx");
        OpenXmlTestDocs.Create(path, d => OpenXmlTestDocs.AddParagraph(d, "没有图片"));

        var result = await ((IFileProcessor)ExtractProcessor).ExecuteAsync(
            new ExtractImagesOptions(), Context(path), CancellationToken.None);

        Assert.True(result.IsSuccess, result.Message);
        Assert.Contains("未找到图片", result.Message);
        Assert.False(Directory.Exists(Path.Combine(folder.FullPath, "plain_图片")));
    }

    [Fact]
    public async Task ExtractImages_RejectsIllegalFolderSuffix()
    {
        using var folder = new TempFolder().Create();
        var path = Path.Combine(folder.FullPath, "a.docx");
        OpenXmlTestDocs.Create(path, d => OpenXmlTestDocs.AddParagraph(d, "x"));

        var result = await ((IFileProcessor)ExtractProcessor).ExecuteAsync(
            new ExtractImagesOptions { FolderSuffix = "bad/name" }, Context(path), CancellationToken.None);

        Assert.False(result.IsSuccess);
        Assert.Contains("非法字符", result.Message);
    }

    [Fact]
    public async Task ExtractImages_IsReadOnlyAndDoesNotValidateOrSaveMainDocument()
    {
        using var folder = new TempFolder().Create();
        var path = Path.Combine(folder.FullPath, "invalid-body.docx");
        OpenXmlTestDocs.Create(path, d =>
        {
            OpenXmlTestDocs.AddParagraph(d, "正文");
            d.MainDocumentPart!.Document!.Body!.Append(new Text("invalid child at body level"));
            var png = d.MainDocumentPart.AddImagePart(ImagePartType.Png);
            using var stream = png.GetStream(FileMode.Create, FileAccess.Write);
            stream.Write(PngBytes);
        });

        var result = await ((IFileProcessor)ExtractProcessor).ExecuteAsync(
            new ExtractImagesOptions(), Context(path), CancellationToken.None);

        Assert.True(result.IsSuccess, result.Message);
        Assert.Contains("已提取 1 张图片", result.Message);
    }

    // ---------- 清理隐私元数据 ----------

    private static string CreateMetadataDoc(TempFolder folder)
    {
        var path = Path.Combine(folder.FullPath, "meta.docx");
        OpenXmlTestDocs.Create(path, d =>
        {
            OpenXmlTestDocs.AddParagraph(d, "正文保留");
            var properties = d.PackageProperties;
            properties.Creator = "Alice";
            properties.LastModifiedBy = "Bob";
            properties.Title = "秘密标题";
            properties.Subject = "主题";
            properties.Keywords = "关键字";
            properties.Description = "备注说明";
            properties.Category = "分类";
            properties.Revision = "3";
            properties.Created = new DateTime(2020, 1, 2);
            properties.Modified = new DateTime(2021, 3, 4);

            var extended = d.AddExtendedFilePropertiesPart();
            extended.Properties = new DocumentFormat.OpenXml.ExtendedProperties.Properties(
                new DocumentFormat.OpenXml.ExtendedProperties.Company("ACME"),
                new DocumentFormat.OpenXml.ExtendedProperties.Manager("Boss"),
                new DocumentFormat.OpenXml.ExtendedProperties.HyperlinkBase("http://secret.example"),
                new DocumentFormat.OpenXml.ExtendedProperties.Template(@"C:\secret\template.dotx"),
                new DocumentFormat.OpenXml.ExtendedProperties.Application("TestApp"));
            extended.Properties.Save();

            var custom = d.AddCustomFilePropertiesPart();
            custom.Properties = new DocumentFormat.OpenXml.CustomProperties.Properties(
                new DocumentFormat.OpenXml.CustomProperties.CustomDocumentProperty(
                    new DocumentFormat.OpenXml.VariantTypes.VTLPWSTR("secret value"))
                {
                    FormatId = "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}",
                    PropertyId = 2,
                    Name = "SecretCustom",
                });
            custom.Properties.Save();
        });
        return path;
    }

    [Fact]
    public async Task CleanMetadata_ClearsCoreExtendedAndCustomPropertiesButKeepsContent()
    {
        using var folder = new TempFolder().Create();
        var path = CreateMetadataDoc(folder);

        var result = await ((IFileProcessor)CleanProcessor).ExecuteAsync(
            new CleanMetadataOptions(), Context(path), CancellationToken.None);

        Assert.True(result.IsSuccess, result.Message);
        Assert.Contains("已清理", result.Message);
        using var document = WordprocessingDocument.Open(path, false);
        var props = document.PackageProperties;
        Assert.True(string.IsNullOrEmpty(props.Creator));
        Assert.True(string.IsNullOrEmpty(props.LastModifiedBy));
        Assert.True(string.IsNullOrEmpty(props.Title));
        Assert.True(string.IsNullOrEmpty(props.Subject));
        Assert.True(string.IsNullOrEmpty(props.Keywords));
        Assert.True(string.IsNullOrEmpty(props.Description));
        Assert.True(string.IsNullOrEmpty(props.Category));
        Assert.True(string.IsNullOrEmpty(props.Revision));
        Assert.Null(props.Created);
        Assert.Null(props.Modified);

        var extendedText = document.ExtendedFilePropertiesPart?.Properties?.OuterXml ?? string.Empty;
        Assert.DoesNotContain("ACME", extendedText);
        Assert.DoesNotContain("Boss", extendedText);
        Assert.DoesNotContain("secret.example", extendedText);
        Assert.DoesNotContain("template.dotx", extendedText);
        Assert.Contains("TestApp", extendedText);       // 应用程序名不算隐私，保留

        Assert.Null(document.CustomFilePropertiesPart);
        Assert.Equal("正文保留", document.MainDocumentPart!.Document!.Body!.InnerText);
    }

    [Fact]
    public async Task CleanMetadata_SecondRunFindsNothingToClean()
    {
        using var folder = new TempFolder().Create();
        var path = CreateMetadataDoc(folder);
        var processor = (IFileProcessor)CleanProcessor;
        var first = await processor.ExecuteAsync(new CleanMetadataOptions(), Context(path), CancellationToken.None);
        Assert.True(first.IsSuccess, first.Message);

        var second = await processor.ExecuteAsync(new CleanMetadataOptions(), Context(path), CancellationToken.None);

        Assert.True(second.IsSuccess, second.Message);
        Assert.Contains("未发现", second.Message);
    }

    [Fact]
    public async Task CleanMetadata_RequiresAtLeastOneOption()
    {
        using var folder = new TempFolder().Create();
        var path = CreateMetadataDoc(folder);

        var result = await ((IFileProcessor)CleanProcessor).ExecuteAsync(
            new CleanMetadataOptions { ClearCoreProperties = false, ClearAppProperties = false, RemoveCustomProperties = false },
            Context(path), CancellationToken.None);

        Assert.False(result.IsSuccess);
        Assert.Contains("至少勾选一项", result.Message);
    }

    [Fact]
    public async Task CleanMetadata_RespectsIndividualSwitches()
    {
        using var folder = new TempFolder().Create();
        var path = CreateMetadataDoc(folder);

        var result = await ((IFileProcessor)CleanProcessor).ExecuteAsync(
            new CleanMetadataOptions { ClearCoreProperties = false, ClearAppProperties = true, RemoveCustomProperties = false },
            Context(path), CancellationToken.None);

        Assert.True(result.IsSuccess, result.Message);
        using var document = WordprocessingDocument.Open(path, false);
        Assert.Equal("Alice", document.PackageProperties.Creator);
        Assert.NotNull(document.CustomFilePropertiesPart);
        Assert.DoesNotContain("ACME", document.ExtendedFilePropertiesPart?.Properties?.OuterXml ?? string.Empty);
    }

    [Fact]
    public void NewExtendedPropertyErrorIsRejectedAndOriginalIsUnchanged()
    {
        using var folder = new TempFolder().Create();
        var path = CreateMetadataDoc(folder);
        var before = File.ReadAllBytes(path);

        var result = OpenXmlSupport.Edit(path, document =>
        {
            document.ExtendedFilePropertiesPart!.Properties!.AppendChild(
                new OpenXmlUnknownElement("x", "Bogus", "urn:invalid"));
            return (ProcessResult.Ok("modified"), true);
        }, OpenXmlValidationScope.ExtendedProperties, CancellationToken.None);

        Assert.False(result.IsSuccess);
        Assert.Contains("未通过 OpenXML 校验", result.Message);
        Assert.Equal(before, File.ReadAllBytes(path));
        Assert.DoesNotContain(Directory.EnumerateFiles(folder.FullPath), f => f.EndsWith(".tmp", StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public async Task CleanMetadata_RemovesCustomPropertiesRelationship()
    {
        using var folder = new TempFolder().Create();
        var path = CreateMetadataDoc(folder);

        var result = await ((IFileProcessor)CleanProcessor).ExecuteAsync(
            new CleanMetadataOptions(), Context(path), CancellationToken.None);

        Assert.True(result.IsSuccess, result.Message);
        using (var document = WordprocessingDocument.Open(path, false))
            Assert.Null(document.CustomFilePropertiesPart);
        using var zip = ZipFile.OpenRead(path);
        Assert.DoesNotContain(zip.Entries, e => e.FullName.EndsWith("custom.xml", StringComparison.OrdinalIgnoreCase));
        var rels = zip.GetEntry("_rels/.rels");
        Assert.NotNull(rels);
        using var reader = new StreamReader(rels!.Open());
        Assert.DoesNotContain("custom-properties", reader.ReadToEnd(), StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public async Task CleanMetadata_CanRemoveCommentsAndRevisions()
    {
        using var folder = new TempFolder().Create();
        var path = Path.Combine(folder.FullPath, "comments.docx");
        OpenXmlTestDocs.Create(path, d =>
        {
            OpenXmlTestDocs.AddParagraph(d, "保留文本");
            var main = d.MainDocumentPart!;
            var commentsPart = main.AddNewPart<WordprocessingCommentsPart>();
            commentsPart.Comments = new DocumentFormat.OpenXml.Wordprocessing.Comments(
                new DocumentFormat.OpenXml.Wordprocessing.Comment(
                    new DocumentFormat.OpenXml.Wordprocessing.Paragraph(
                        new DocumentFormat.OpenXml.Wordprocessing.Run(
                            new DocumentFormat.OpenXml.Wordprocessing.Text("批注内容"))))
                { Id = "0", Author = "Reviewer" });
            commentsPart.Comments.Save();
            var paragraph = main.Document!.Body!.Elements<DocumentFormat.OpenXml.Wordprocessing.Paragraph>().First();
            var run = paragraph.Elements<DocumentFormat.OpenXml.Wordprocessing.Run>().First();
            run.AppendChild(new DocumentFormat.OpenXml.Wordprocessing.CommentReference { Id = "0" });
            main.Document!.Body!.Append(new DocumentFormat.OpenXml.Wordprocessing.Paragraph(
                new DocumentFormat.OpenXml.Wordprocessing.InsertedRun(
                    new DocumentFormat.OpenXml.Wordprocessing.Run(
                        new DocumentFormat.OpenXml.Wordprocessing.Text("新增修订文本")))
                { Author = "Reviewer", Date = new DateTime(2024, 1, 1), Id = "1" }));
        });

        var result = await ((IFileProcessor)CleanProcessor).ExecuteAsync(
            new CleanMetadataOptions
            {
                ClearCoreProperties = false,
                ClearAppProperties = false,
                RemoveCustomProperties = false,
                RemoveComments = true,
                RemoveRevisions = true,
            },
            Context(path), CancellationToken.None);

        Assert.True(result.IsSuccess, result.Message);
        using var document = WordprocessingDocument.Open(path, false);
        Assert.Null(document.MainDocumentPart!.WordprocessingCommentsPart);
        var bodyXml = document.MainDocumentPart.Document!.Body!.OuterXml;
        Assert.DoesNotContain("InsertedRun", bodyXml);
        Assert.Contains("新增修订文本", bodyXml);
        Assert.Contains("保留文本", bodyXml);
    }

    [Fact]
    public async Task CleanMetadata_RemovesCommentsInEveryStoryAndHandlesDeletedRevisions()
    {
        using var folder = new TempFolder().Create();
        var path = Path.Combine(folder.FullPath, "stories.docx");
        OpenXmlTestDocs.Create(path, d =>
        {
            var main = d.MainDocumentPart!;
            var body = main.Document!.Body!;
            var paragraph = OpenXmlTestDocs.AddParagraph(d, "保留正文");
            var run = paragraph.Elements<DocumentFormat.OpenXml.Wordprocessing.Run>().First();
            run.Append(new DocumentFormat.OpenXml.Wordprocessing.CommentRangeStart { Id = "0" });
            run.Append(new DocumentFormat.OpenXml.Wordprocessing.CommentReference { Id = "0" });
            run.Append(new DocumentFormat.OpenXml.Wordprocessing.CommentRangeEnd { Id = "0" });
            // 删除的文本应被丢弃，未修订的文字保留
            body.Append(new DocumentFormat.OpenXml.Wordprocessing.Paragraph(
                new DocumentFormat.OpenXml.Wordprocessing.Run(new DocumentFormat.OpenXml.Wordprocessing.Text("保留")),
                new DocumentFormat.OpenXml.Wordprocessing.DeletedRun(
                    new DocumentFormat.OpenXml.Wordprocessing.Run(new DocumentFormat.OpenXml.Wordprocessing.DeletedText("删掉的文字")))));

            var headerPart = main.AddNewPart<HeaderPart>();
            headerPart.Header = new DocumentFormat.OpenXml.Wordprocessing.Header(
                new DocumentFormat.OpenXml.Wordprocessing.Paragraph(
                    new DocumentFormat.OpenXml.Wordprocessing.Run(
                        new DocumentFormat.OpenXml.Wordprocessing.CommentRangeStart { Id = "0" },
                        new DocumentFormat.OpenXml.Wordprocessing.Text("页眉内容"),
                        new DocumentFormat.OpenXml.Wordprocessing.CommentReference { Id = "0" },
                        new DocumentFormat.OpenXml.Wordprocessing.CommentRangeEnd { Id = "0" })));
            headerPart.Header.Save();

            var commentsPart = main.AddNewPart<WordprocessingCommentsPart>();
            commentsPart.Comments = new DocumentFormat.OpenXml.Wordprocessing.Comments(
                new DocumentFormat.OpenXml.Wordprocessing.Comment(
                    new DocumentFormat.OpenXml.Wordprocessing.Paragraph(
                        new DocumentFormat.OpenXml.Wordprocessing.Run(
                            new DocumentFormat.OpenXml.Wordprocessing.Text("批注"))))
                { Id = "0", Author = "Reviewer" });
            commentsPart.Comments.Save();
        });

        var result = await ((IFileProcessor)CleanProcessor).ExecuteAsync(
            new CleanMetadataOptions
            {
                ClearCoreProperties = false,
                ClearAppProperties = false,
                RemoveCustomProperties = false,
                RemoveComments = true,
                RemoveRevisions = true,
            }, Context(path), CancellationToken.None);

        Assert.True(result.IsSuccess, result.Message);
        using var document = WordprocessingDocument.Open(path, false);
        Assert.Null(document.MainDocumentPart!.WordprocessingCommentsPart);
        var headerXml = document.MainDocumentPart.HeaderParts.Single().Header!.OuterXml;
        // 页眉 XML 含 w14 的 commentsId/people 等命名空间声明，检查元素标签而不是裸子串
        var header = document.MainDocumentPart.HeaderParts.Single().Header!;
        Assert.Empty(header.Descendants<DocumentFormat.OpenXml.Wordprocessing.CommentReference>());
        Assert.Empty(header.Descendants<DocumentFormat.OpenXml.Wordprocessing.CommentRangeStart>());
        Assert.Empty(header.Descendants<DocumentFormat.OpenXml.Wordprocessing.CommentRangeEnd>());
        Assert.Contains("页眉内容", headerXml);
        var bodyXml = document.MainDocumentPart.Document!.Body!.OuterXml;
        Assert.DoesNotContain("deleted", bodyXml, StringComparison.OrdinalIgnoreCase);
        Assert.DoesNotContain("删掉的文字", bodyXml);
        Assert.Contains("保留正文", bodyXml);
        Assert.Contains("保留", bodyXml);
    }

    [Fact]
    public async Task CleanMetadata_FailsExplicitlyOnParagraphMarkRevisionsInsteadOfWritingPartialResult()
    {
        using var folder = new TempFolder().Create();
        var path = Path.Combine(folder.FullPath, "para-mark-revision.docx");
        OpenXmlTestDocs.Create(path, d =>
        {
            var body = d.MainDocumentPart!.Document!.Body!;
            body.Append(new DocumentFormat.OpenXml.Wordprocessing.Paragraph(
                new DocumentFormat.OpenXml.Wordprocessing.ParagraphProperties(
                    new DocumentFormat.OpenXml.Wordprocessing.RunProperties(
                        new DocumentFormat.OpenXml.Wordprocessing.Deleted { Author = "Reviewer", Id = "1" })),
                new DocumentFormat.OpenXml.Wordprocessing.Run(new DocumentFormat.OpenXml.Wordprocessing.Text("段落标记被删除"))));
        });
        var before = File.ReadAllBytes(path);

        var result = await ((IFileProcessor)CleanProcessor).ExecuteAsync(
            new CleanMetadataOptions
            {
                ClearCoreProperties = false,
                ClearAppProperties = false,
                RemoveCustomProperties = false,
                RemoveRevisions = true,
            }, Context(path), CancellationToken.None);

        Assert.False(result.IsSuccess);
        Assert.Contains("段落标记", result.Message);
        Assert.Equal(before, File.ReadAllBytes(path));
    }

    [Fact]
    public async Task CleanMetadata_AcceptsInsertionsInARealWordProducedDocument()
    {
        using var folder = new TempFolder().Create();
        var path = RepoFixtures.Copy("revisions.docx", folder.FullPath);
        using (var document = WordprocessingDocument.Open(path, false))
            Assert.NotEmpty(document.MainDocumentPart!.Document!.Body!.Descendants<DocumentFormat.OpenXml.Wordprocessing.InsertedRun>());

        var result = await ((IFileProcessor)CleanProcessor).ExecuteAsync(
            new CleanMetadataOptions
            {
                ClearCoreProperties = false,
                ClearAppProperties = false,
                RemoveCustomProperties = false,
                RemoveRevisions = true,
            }, Context(path), CancellationToken.None);

        Assert.True(result.IsSuccess, result.Message);
        using var cleaned = WordprocessingDocument.Open(path, false);
        var bodyXml = cleaned.MainDocumentPart!.Document!.Body!.OuterXml;
        Assert.DoesNotContain("<w:ins ", bodyXml);
        Assert.Contains("TRK_TOKEN 正文。", bodyXml);       // 插入内容被接受，正文不丢
    }

    [Fact]
    public async Task ExtractImages_ContentTypeAndMinSizeFiltersWork()
    {
        using var folder = new TempFolder().Create();
        var path = Path.Combine(folder.FullPath, "images.docx");
        OpenXmlTestDocs.Create(path, d =>
        {
            OpenXmlTestDocs.AddParagraph(d, "正文");
            var main = d.MainDocumentPart!;
            var png = main.AddImagePart(ImagePartType.Png);
            using (var stream = png.GetStream(FileMode.Create, FileAccess.Write)) stream.Write(PngBytes);
            var jpeg = main.AddImagePart(ImagePartType.Jpeg);
            using (var stream = jpeg.GetStream(FileMode.Create, FileAccess.Write)) stream.Write(JpegBytes);
        });

        var result = await ((IFileProcessor)ExtractProcessor).ExecuteAsync(
            new ExtractImagesOptions { ContentTypeFilter = "image/png", MinSizeBytes = 10 },
            Context(path), CancellationToken.None);

        Assert.True(result.IsSuccess, result.Message);
        Assert.Contains("已提取 1 张图片", result.Message);
        var files = Directory.GetFiles(Path.Combine(folder.FullPath, "images_图片"));
        Assert.Single(files, f => !f.EndsWith(".csv", StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public async Task ExtractImages_EachFilterWorksIndependently()
    {
        using var folder = new TempFolder().Create();
        var path = Path.Combine(folder.FullPath, "images.docx");
        OpenXmlTestDocs.Create(path, d =>
        {
            OpenXmlTestDocs.AddParagraph(d, "正文");
            var main = d.MainDocumentPart!;
            var png = main.AddImagePart(ImagePartType.Png);
            using (var stream = png.GetStream(FileMode.Create, FileAccess.Write)) stream.Write(PngBytes);      // 68 字节
            var jpeg = main.AddImagePart(ImagePartType.Jpeg);
            using (var stream = jpeg.GetStream(FileMode.Create, FileAccess.Write)) stream.Write(JpegBytes);     // 13 字节
        });
        var processor = (IFileProcessor)ExtractProcessor;

        int CountImages(string message)
        {
            var match = System.Text.RegularExpressions.Regex.Match(message, @"已提取 (\d+) 张图片");
            Assert.True(match.Success, message);
            return int.Parse(match.Groups[1].Value);
        }

        var all = await processor.ExecuteAsync(new ExtractImagesOptions(), Context(path), CancellationToken.None);
        Assert.Equal(2, CountImages(all.Message));

        var pngOnly = await processor.ExecuteAsync(new ExtractImagesOptions { ContentTypeFilter = "png" }, Context(path), CancellationToken.None);
        Assert.Equal(1, CountImages(pngOnly.Message));

        var sizeOnly = await processor.ExecuteAsync(new ExtractImagesOptions { MinSizeBytes = JpegBytes.Length + 1 }, Context(path), CancellationToken.None);
        Assert.Equal(1, CountImages(sizeOnly.Message));

        var exactBoundary = await processor.ExecuteAsync(new ExtractImagesOptions { MinSizeBytes = PngBytes.Length }, Context(path), CancellationToken.None);
        Assert.Equal(1, CountImages(exactBoundary.Message));

        var none = await processor.ExecuteAsync(new ExtractImagesOptions { MinSizeBytes = PngBytes.Length + 1 }, Context(path), CancellationToken.None);
        Assert.Contains("未找到图片", none.Message);
    }
}
