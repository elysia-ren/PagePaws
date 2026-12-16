using System.Text;
using DocBatchMaster.Core.Settings;

namespace DocBatchMaster.Core.Reporting;

/// <summary>本地诊断信息导出：只包含版本、系统/引擎探测结果、设置和日志位置，不包含文档内容，不自动上传。</summary>
public static class DiagnosticReportWriter
{
    public static string Write(
        string destinationDirectory,
        string appVersion,
        string engineInfo,
        string officeProbe,
        AppSettings settings,
        string logDirectory,
        DateTime timestamp)
    {
        Directory.CreateDirectory(destinationDirectory);
        var path = Path.Combine(destinationDirectory, $"PagePaws-诊断信息_{timestamp:yyyyMMdd_HHmmss}.txt");
        var builder = new StringBuilder();
        builder.AppendLine("PagePaws 本地诊断信息");
        builder.AppendLine("说明：本文件由用户手动导出，不包含文档内容，不自动上传。");
        builder.AppendLine($"导出时间：{timestamp:yyyy-MM-dd HH:mm:ss}");
        builder.AppendLine($"应用版本：{appVersion}");
        builder.AppendLine($"系统：{Environment.OSVersion}（{(Environment.Is64BitOperatingSystem ? "64" : "32")} 位）");
        builder.AppendLine($"运行时：{Environment.Version}");
        builder.AppendLine();
        builder.AppendLine("== 文档引擎 ==");
        builder.AppendLine(engineInfo);
        builder.AppendLine(officeProbe);
        builder.AppendLine();
        builder.AppendLine("== 当前设置 ==");
        builder.AppendLine($"引擎偏好：{settings.Engine}");
        builder.AppendLine($"输出目录：{settings.OutputDirectory}");
        builder.AppendLine($"窗口：{settings.WindowWidth}x{settings.WindowHeight}，最大化={settings.WindowMaximized}");
        builder.AppendLine($"设置结构版本：{settings.SchemaVersion}");
        builder.AppendLine($"日志目录：{logDirectory}");
        File.WriteAllText(path, builder.ToString(), new UTF8Encoding(encoderShouldEmitUTF8Identifier: true));
        return path;
    }
}
