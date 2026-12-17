using DocBatchMaster.Core.Files;
using DocBatchMaster.Tests.Support;
using System.IO.Compression;

namespace DocBatchMaster.Tests.Core;

public sealed class FileInspectorTests
{
    private static readonly byte[] OleHeader = { 0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1, 0, 0, 0, 0 };

    private static string BinaryFile(TempFolder folder, string name, byte[] bytes)
    {
        var full = Path.Combine(folder.FullPath, name);
        File.WriteAllBytes(full, bytes);
        return full;
    }

    [Fact]
    public void RecognizesOoxmlByZipSignature()
    {
        using var folder = new TempFolder().Create();
        var docx = Path.Combine(folder.FullPath, "a.docx");
        OpenXmlTestDocs.Create(docx, d => OpenXmlTestDocs.AddParagraph(d, "正文"));

        Assert.Equal(FileHealth.Ok, FileInspector.Inspect(docx));
    }

    [Fact]
    public void TreatsAPackageWithoutMainDocumentPartAsCorrupt()
    {
        using var folder = new TempFolder().Create();
        var docx = Path.Combine(folder.FullPath, "only-types.docx");
        using (var archive = ZipFile.Open(docx, ZipArchiveMode.Create))
        {
            using (var writer = new StreamWriter(archive.CreateEntry("[Content_Types].xml").Open()))
                writer.Write("<Types/>");
            archive.CreateEntry("word/document.xml");    // 只有条目名，没有关系和正文主部件
        }

        Assert.Equal(FileHealth.Corrupt, FileInspector.Inspect(docx));
    }

    [Fact]
    public void TreatsAZipHeaderWithoutAValidPackageAsCorrupt()
    {
        using var folder = new TempFolder().Create();
        var docx = BinaryFile(folder, "broken.docx", [0x50, 0x4B, 0x03, 0x04, 0x14, 0x00, 0xFF, 0xFF]);

        Assert.Equal(FileHealth.Corrupt, FileInspector.Inspect(docx));
    }

    [Fact]
    public void TreatsAZipWithoutContentTypesAsCorrupt()
    {
        using var folder = new TempFolder().Create();
        var docx = Path.Combine(folder.FullPath, "no-types.docx");
        using (var archive = ZipFile.Open(docx, ZipArchiveMode.Create))
        {
            archive.CreateEntry("word/document.xml");
        }

        Assert.Equal(FileHealth.Corrupt, FileInspector.Inspect(docx));
    }

    [Fact]
    public void TreatsOleContentWithAnOoxmlExtensionAsLegacyOrProtected()
    {
        using var folder = new TempFolder().Create();

        // 加密的 .docx 在磁盘上就是 OLE 复合文件；改了后缀的 .doc 也是
        Assert.Equal(FileHealth.LegacyOrProtected, FileInspector.Inspect(BinaryFile(folder, "encrypted.docx", OleHeader)));
    }

    [Fact]
    public void FlagsContentThatMatchesNeitherFormat()
    {
        using var folder = new TempFolder().Create();
        var renamed = BinaryFile(folder, "renamed.docx", "其实是个文本文件"u8.ToArray());

        Assert.Equal(FileHealth.WrongExtension, FileInspector.Inspect(renamed));
    }

    [Fact]
    public void LeavesLegacyFormatsToTheEngine()
    {
        using var folder = new TempFolder().Create();
        var doc = BinaryFile(folder, "a.doc", OleHeader);
        var rtf = folder.File("b.rtf", "{\\rtf1}");

        Assert.Equal(FileHealth.Ok, FileInspector.Inspect(doc));
        Assert.Equal(FileHealth.Ok, FileInspector.Inspect(rtf));
    }

    [Fact]
    public void ReportsMissingOrEmptyFilesAsUnreadableOrWrong()
    {
        using var folder = new TempFolder().Create();
        var empty = BinaryFile(folder, "empty.docx", []);

        Assert.Equal(FileHealth.Unreadable, FileInspector.Inspect(Path.Combine(folder.FullPath, "missing.docx")));
        Assert.Equal(FileHealth.WrongExtension, FileInspector.Inspect(empty));
    }
}
