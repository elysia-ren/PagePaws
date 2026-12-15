namespace DocBatchMaster.Core.Settings;

/// <summary>界面设置。保存在 <c>%LocalAppData%\DocBatchMaster\settings.json</c>，改动后自动写回，重启仍在。</summary>
public sealed class AppSettings
{
    /// <summary>引擎偏好：Auto / MicrosoftWord / Wps。</summary>
    public string Engine { get; set; } = "Auto";

    /// <summary>输出目录。空字符串表示使用默认目录。</summary>
    public string OutputDirectory { get; set; } = string.Empty;

    public double WindowWidth { get; set; } = 1180;

    public double WindowHeight { get; set; } = 760;

    public bool WindowMaximized { get; set; }
}
