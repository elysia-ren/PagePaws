using System.Text.Json;

namespace DocBatchMaster.Core.Settings;

/// <summary>settings.json 的读写。读失败（文件不存在、损坏、无权限）一律回落到默认值，不让程序启动不了。</summary>
public sealed class SettingsStore
{
    private static readonly JsonSerializerOptions JsonOptions = new()
    {
        WriteIndented = true,
        PropertyNameCaseInsensitive = true,
    };

    public SettingsStore(string? path = null)
    {
        FilePath = path ?? DefaultPath;
    }

    public string FilePath { get; }

    public static string DefaultPath =>
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "DocBatchMaster", "settings.json");

    public AppSettings Load()
    {
        try
        {
            if (!File.Exists(FilePath)) return Normalize(new AppSettings());
            var json = File.ReadAllText(FilePath);
            return Normalize(JsonSerializer.Deserialize<AppSettings>(json, JsonOptions) ?? new AppSettings());
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or JsonException)
        {
            return Normalize(new AppSettings());
        }
    }

    /// <summary>先写临时文件再替换，避免写到一半崩溃留下损坏的 settings.json。成功返回 true。</summary>
    public bool Save(AppSettings settings)
    {
        try
        {
            var directory = Path.GetDirectoryName(FilePath);
            if (!string.IsNullOrEmpty(directory)) Directory.CreateDirectory(directory);
            var temporary = FilePath + ".tmp";
            File.WriteAllText(temporary, JsonSerializer.Serialize(settings, JsonOptions));
            File.Move(temporary, FilePath, overwrite: true);
            return true;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            return false;
        }
    }

    private static AppSettings Normalize(AppSettings settings)
    {
        if (settings.Engine is not ("Auto" or "MicrosoftWord" or "Wps")) settings.Engine = "Auto";
        settings.OutputDirectory ??= string.Empty;
        if (!double.IsFinite(settings.WindowWidth) || settings.WindowWidth < 600)
            settings.WindowWidth = 1180;
        if (!double.IsFinite(settings.WindowHeight) || settings.WindowHeight < 400)
            settings.WindowHeight = 760;
        return settings;
    }
}
