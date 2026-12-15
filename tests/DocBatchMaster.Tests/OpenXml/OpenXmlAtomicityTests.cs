using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using DocBatchMaster.Core;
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
}
