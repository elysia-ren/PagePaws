using DocBatchMaster.Core.Files;
using DocBatchMaster.Tests.Support;

namespace DocBatchMaster.Tests.Core;

public sealed class PathNormalizerTests
{
    [Fact]
    public void UniquePathReturnsFreePathWhenNoConflictExists()
    {
        using var folder = new TempFolder().Create();
        var path = Path.Combine(folder.FullPath, "new.docx");

        Assert.Equal(path, PathNormalizer.UniquePath(path));
    }

    [Fact]
    public void UniquePathSkipsExistingFilesWithSequenceNumbers()
    {
        using var folder = new TempFolder().Create();
        var first = folder.File("结果.docx", "1");
        folder.File("结果_2.docx", "2");

        Assert.Equal(Path.Combine(folder.FullPath, "结果_3.docx"), PathNormalizer.UniquePath(first));
    }
}
