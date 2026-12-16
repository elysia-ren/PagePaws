using DocBatchMaster.Core.Reporting;
using DocBatchMaster.Core.Settings;
using DocBatchMaster.Tests.Support;

namespace DocBatchMaster.Tests.Core;

public sealed class DiagnosticReportWriterTests
{
    [Fact]
    public void ExportsLocalDiagnosticsWithoutDocumentContent()
    {
        using var folder = new TempFolder().Create();
        var path = DiagnosticReportWriter.Write(
            folder.FullPath,
            "0.3.0",
            "Microsoft Word（x64）",
            "64位视图：Microsoft Word；32位视图：WPS Writer",
            new AppSettings { Engine = "Auto", OutputDirectory = @"D:\out" },
            Path.Combine(folder.FullPath, "logs"),
            new DateTime(2026, 12, 16, 10, 0, 0));
        var text = File.ReadAllText(path);
        Assert.Contains("0.3.0", text);
        Assert.Contains("Microsoft Word", text);
        Assert.Contains("不自动上传", text);
        Assert.DoesNotContain("正文", text);
    }
}
