using DocBatchMaster.Core.Files;
using DocBatchMaster.Tests.Support;

namespace DocBatchMaster.Tests.Core;

public sealed class FileCollectorTests
{
    private static readonly HashSet<string> WordDocs = new(StringComparer.OrdinalIgnoreCase) { ".doc", ".docx" };

    [Fact]
    public void SkipsLockFilesAndUnwantedExtensions()
    {
        using var folder = new TempFolder().Create();
        var docx = folder.File("a.docx");
        folder.File("~$a.docx");          // 引擎打开 a.docx 时生成的锁文件
        folder.File("notes.txt");

        var inputs = FileCollector.Collect([folder.FullPath], WordDocs);

        var input = Assert.Single(inputs);
        Assert.Equal(docx, input.SourcePath);
        Assert.Equal("a.docx", input.RelativePath);
    }

    [Fact]
    public void RecursesFoldersAndKeepsRelativePaths()
    {
        using var folder = new TempFolder().Create();
        var nested = folder.File("子目录/更深/b.docx");
        folder.File("c.doc");

        var inputs = FileCollector.Collect([folder.FullPath], WordDocs);

        Assert.Equal(2, inputs.Count);
        Assert.Contains(inputs, i => i.SourcePath == Path.GetFullPath(nested) && i.RelativePath == Path.Combine("子目录", "更深", "b.docx"));
    }

    [Fact]
    public void CollectsAFileOnlyOnceHoweverOftenItIsDropped()
    {
        using var folder = new TempFolder().Create();
        var docx = folder.File("a.docx");

        var inputs = FileCollector.Collect([docx, folder.FullPath, docx], WordDocs);

        Assert.Single(inputs);
    }

    [Fact]
    public void DoesNotCollectFilesThatLiveInTheOutputDirectory()
    {
        using var folder = new TempFolder().Create();
        folder.File("a.docx");
        folder.File("Output/上次产物.docx");

        var inputs = FileCollector.Collect([folder.FullPath], WordDocs, excludedDirectory: folder.Folder("Output"));

        Assert.Single(inputs);
        Assert.DoesNotContain(inputs, i => i.RelativePath.Contains("上次产物"));
    }

    [Fact]
    public void SameNameInDifferentFoldersGetsASequenceNumber()
    {
        using var folder = new TempFolder().Create();
        var first = folder.File("一季度/报告.docx");
        var second = folder.File("二季度/报告.docx");
        var third = folder.File("三季度/报告.docx");

        var inputs = FileCollector.Collect([first, second, third], WordDocs);      // 按给出的顺序编号

        Assert.Equal(
            new[] { "报告.docx", "报告_2.docx", "报告_3.docx" },
            inputs.Select(i => i.RelativePath).ToArray());
        Assert.Equal(new[] { first, second, third }.Select(Path.GetFullPath).ToArray(), inputs.Select(i => i.SourcePath).ToArray());
    }

    [Fact]
    public void MissingAndUnknownPathsAreIgnored()
    {
        using var folder = new TempFolder().Create();

        var inputs = FileCollector.Collect([Path.Combine(folder.FullPath, "不存在.docx")], WordDocs);

        Assert.Empty(inputs);
    }

    [Fact]
    public void SameStemWithDifferentExtensionsInOneFolderGetsADistinctName()
    {
        using var folder = new TempFolder().Create();
        var doc = folder.File("合同.doc");
        var docx = folder.File("合同.docx");

        var inputs = FileCollector.Collect([doc, docx], WordDocs);

        Assert.Equal(new[] { "合同.doc", "合同_2.docx" }, inputs.Select(i => i.RelativePath).ToArray());
        Assert.Equal(new[] { doc, docx }.Select(Path.GetFullPath).ToArray(), inputs.Select(i => i.SourcePath).ToArray());
    }
}
