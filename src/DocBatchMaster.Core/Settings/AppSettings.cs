using System.Text.Json;
using System.Text.Json.Serialization;

namespace DocBatchMaster.Core.Settings;

/// <summary>界面设置。保存在 <c>%LocalAppData%\PagePaws\settings.json</c>，改动后自动写回，重启仍在。</summary>
public sealed class AppSettings
{
    /// <summary>当前设置文件结构版本。</summary>
    public const int CurrentSchemaVersion = 2;

    /// <summary>设置文件结构版本；旧版文件没有该字段，读取时按 v1 迁移到当前版本。</summary>
    public int SchemaVersion { get; set; } = CurrentSchemaVersion;

    /// <summary>引擎偏好：Auto / MicrosoftWord / Wps。</summary>
    public string Engine { get; set; } = "Auto";

    /// <summary>输出目录。空字符串表示使用默认目录。</summary>
    public string OutputDirectory { get; set; } = string.Empty;

    public double WindowWidth { get; set; } = 1180;

    public double WindowHeight { get; set; } = 760;

    public bool WindowMaximized { get; set; }

    /// <summary>读取旧版/未知字段时保留的原始 JSON 扩展数据；本版本不解释它们，但写回时不丢失。</summary>
    [JsonExtensionData]
    public Dictionary<string, JsonElement>? ExtensionData { get; set; }
}
