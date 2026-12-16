namespace DocBatchMaster.Core.Settings;

/// <summary>界面设置。保存在 <c>%LocalAppData%\PagePaws\settings.json</c>，改动后自动写回，重启仍在。</summary>
public sealed class AppSettings
{
    /// <summary>设置文件结构版本；缺省为 1（旧版），用于后续字段迁移。</summary>
    public int SchemaVersion { get; set; } = 1;

    /// <summary>引擎偏好：Auto / MicrosoftWord / Wps。</summary>
    public string Engine { get; set; } = "Auto";

    /// <summary>输出目录。空字符串表示使用默认目录。</summary>
    public string OutputDirectory { get; set; } = string.Empty;

    public double WindowWidth { get; set; } = 1180;

    public double WindowHeight { get; set; } = 760;

    public bool WindowMaximized { get; set; }

    /// <summary>是否记录处理诊断信息（仅本地日志）。</summary>
    public bool KeepDiagnosticLogs { get; set; } = true;
}
