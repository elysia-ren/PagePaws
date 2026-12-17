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

    private AppSettings _current = new();
    private bool _needsBackupBeforeOverwrite;

    /// <summary>最近一次读取/保存所用的设置对象；UI 修改后写回它，保留未知字段与更高版本号。</summary>
    public AppSettings Current => _current;

    public AppSettings Load()
    {
        try
        {
            if (!File.Exists(FilePath))
            {
                _current = Normalize(new AppSettings());
                return _current;
            }
            var json = File.ReadAllText(FilePath);
            _current = Normalize(JsonSerializer.Deserialize<AppSettings>(json, JsonOptions) ?? new AppSettings());
            return _current;
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or JsonException)
        {
            // 文件损坏/暂时不可读时先保留原文件备份（只尝试一次，备份失败不阻断启动），绝不静默被默认值覆盖。
            TryBackupUnreadable(ex);
            _current = Normalize(new AppSettings());
            _needsBackupBeforeOverwrite = true;
            return _current;
        }
    }

    private void TryBackupUnreadable(Exception original)
    {
        try
        {
            if (!File.Exists(FilePath)) return;
            var backup = FilePath + ".unreadable.bak";
            File.Copy(FilePath, backup, overwrite: true);
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            // 连备份都做不到（比如无权限）时保持原文件不动；Save 会跳过覆盖以免抹掉用户数据
        }
    }

    /// <summary>先写临时文件再替换，避免写到一半崩溃留下损坏的 settings.json。成功返回 true。</summary>
    public bool Save(AppSettings settings)
    {
        if (settings is null) return false;
        var directory = Path.GetDirectoryName(FilePath);
        // 读取失败且原文件仍在时不要用默认值覆盖它；只有备份成功才允许继续。
        if (_needsBackupBeforeOverwrite && File.Exists(FilePath))
        {
            var backupPath = Path.Combine(directory ?? string.Empty, "settings.unreadable.bak");
            try { File.Copy(FilePath, backupPath, overwrite: true); }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { return false; }
        }
        _needsBackupBeforeOverwrite = false;
        var temporary = FilePath + "." + Guid.NewGuid().ToString("N") + ".tmp";
        try
        {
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
        if (settings.SchemaVersion < AppSettings.CurrentSchemaVersion)
        {
            // 旧版设置文件没有版本字段（或仍是 v1）：已知字段已随反序列化读出，升级版本号；
            // 新的已知字段取默认值，已有设置不丢失。
            settings.SchemaVersion = AppSettings.CurrentSchemaVersion;
        }
        // 更高版本写出的文件只读取已知字段并保留其版本号，写回时不会把它降级。
        else if (settings.SchemaVersion > AppSettings.CurrentSchemaVersion)
        {
            // 保留未来版本号，等待更高版本的应用继续处理。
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
