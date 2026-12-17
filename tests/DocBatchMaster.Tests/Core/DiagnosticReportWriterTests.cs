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

    [Fact]
    public void IncludesHostStatusAndRecentLogWhenProvided()
    {
        using var folder = new TempFolder().Create();
        var logDir = folder.Folder("logs");
        File.WriteAllText(Path.Combine(logDir, "log-20261217.txt"),
            string.Join(Environment.NewLine, Enumerable.Range(1, 260).Select(i => $"line {i}")), System.Text.Encoding.UTF8);

        var recent = DiagnosticReportWriter.ReadRecentLog(logDir);
        var path = DiagnosticReportWriter.Write(
            folder.Folder("out"), "0.3.1", "Microsoft Word（x64）", "probe",
            new AppSettings(), logDir, new DateTime(2026, 12, 17, 1, 2, 3),
            hostStatus: "EngineHost.x64：运行中，PID 1234",
            recentLog: recent);
        var text = File.ReadAllText(path);

        Assert.Contains("引擎宿主状态", text);
        Assert.Contains("PID 1234", text);
        Assert.Contains("line 260", text);
        Assert.DoesNotContain("line 60\r\nline 61", text);   // 260 行只保留最后 200 行
        Assert.DoesNotContain("line 60\nline 61", text);
    }
}
