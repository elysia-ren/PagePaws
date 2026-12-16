using System.Text.Json;
using System.Text;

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
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "PagePaws", "settings.json");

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
        var temporary = FilePath + "." + Guid.NewGuid().ToString("N") + ".tmp";
        try
        {
            var directory = Path.GetDirectoryName(FilePath);
            if (!string.IsNullOrEmpty(directory)) Directory.CreateDirectory(directory);
            var bytes = Encoding.UTF8.GetBytes(JsonSerializer.Serialize(settings, JsonOptions));
            using (var stream = new FileStream(temporary, FileMode.CreateNew, FileAccess.Write, FileShare.None))
            {
                stream.Write(bytes);
                stream.Flush(flushToDisk: true);
            }
            File.Move(temporary, FilePath, overwrite: true);
            return true;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            return false;
        }
        finally
        {
            try { if (File.Exists(temporary)) File.Delete(temporary); }
            catch (Exception) { /* 临时文件清理失败不影响本次结果 */ }
        }
    }

    private static AppSettings Normalize(AppSettings settings)
    {
        if (settings.SchemaVersion <= 0)
        {
            // 旧版设置文件没有版本字段：按 v1 处理并升级到当前结构。
            settings.SchemaVersion = 2;
        }
        else if (settings.SchemaVersion > 2)
        {
            // 更高版本写出的设置：只读取已知字段，不覆盖未知字段。
            settings.SchemaVersion = 2;
        }

        if (settings.Engine is not ("Auto" or "MicrosoftWord" or "Wps")) settings.Engine = "Auto";
        settings.OutputDirectory ??= string.Empty;
        if (!double.IsFinite(settings.WindowWidth) || settings.WindowWidth < 600)
            settings.WindowWidth = 1180;
        if (!double.IsFinite(settings.WindowHeight) || settings.WindowHeight < 400)
            settings.WindowHeight = 760;
        return settings;
    }
}
