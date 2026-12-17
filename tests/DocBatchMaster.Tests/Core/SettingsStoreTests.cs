using DocBatchMaster.Core.Settings;
using System.Text;

namespace DocBatchMaster.Tests.Core;

public sealed class SettingsStoreTests
{
    private static string TempPath()
        => Path.Combine(Path.GetTempPath(), "dbm-settings-tests", Guid.NewGuid().ToString("N"), "settings.json");

    [Fact]
    public void 保存后重新加载设置仍在()
    {
        var path = TempPath();
        try
        {
            var store = new SettingsStore(path);
            Assert.True(store.Save(new AppSettings
            {
                Engine = "Wps",
                OutputDirectory = @"D:\输出",
                WindowWidth = 1000,
                WindowHeight = 700,
                WindowMaximized = true,
            }));

            var loaded = new SettingsStore(path).Load();

            Assert.Equal("Wps", loaded.Engine);
            Assert.Equal(@"D:\输出", loaded.OutputDirectory);
            Assert.Equal(1000, loaded.WindowWidth);
            Assert.Equal(700, loaded.WindowHeight);
            Assert.True(loaded.WindowMaximized);
        }
        finally
        {
            Directory.Delete(Path.GetDirectoryName(path)!, recursive: true);
        }
    }

    [Fact]
    public void 文件不存在时返回默认值()
    {
        var settings = new SettingsStore(TempPath()).Load();

        Assert.Equal("Auto", settings.Engine);
        Assert.Equal(string.Empty, settings.OutputDirectory);
        Assert.Equal(1180, settings.WindowWidth);
        Assert.Equal(760, settings.WindowHeight);
        Assert.False(settings.WindowMaximized);
    }

    [Fact]
    public void 保存成功后不残留临时文件()
    {
        var path = TempPath();
        try
        {
            var store = new SettingsStore(path);
            Assert.True(store.Save(new AppSettings()));

            Assert.DoesNotContain(
                Directory.EnumerateFiles(Path.GetDirectoryName(path)!),
                file => file.EndsWith(".tmp", StringComparison.OrdinalIgnoreCase));
        }
        finally
        {
            Directory.Delete(Path.GetDirectoryName(path)!, recursive: true);
        }
    }

    [Fact]
    public void 文件损坏时回落到默认值而不抛异常()
    {
        var path = TempPath();
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            File.WriteAllText(path, "{ 这不是 JSON");

            var settings = new SettingsStore(path).Load();

            Assert.Equal("Auto", settings.Engine);
            Assert.Equal(1180, settings.WindowWidth);
        }
        finally
        {
            Directory.Delete(Path.GetDirectoryName(path)!, recursive: true);
        }
    }

    [Fact]
    public void 非法引擎与过小窗口尺寸被纠正()
    {
        var path = TempPath();
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            File.WriteAllText(path, """{"Engine":"NotExists","WindowWidth":10,"WindowHeight":10}""");

            var settings = new SettingsStore(path).Load();

            Assert.Equal("Auto", settings.Engine);
            Assert.Equal(1180, settings.WindowWidth);
            Assert.Equal(760, settings.WindowHeight);
        }
        finally
        {
            Directory.Delete(Path.GetDirectoryName(path)!, recursive: true);
        }
    }

    [Fact]
    public void 旧版无版本设置自动升级到当前版本且不丢字段()
    {
        var path = TempPath();
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            File.WriteAllText(path, """{"Engine":"Wps","OutputDirectory":"D:\\旧输出","WindowWidth":1000,"WindowHeight":700,"WindowMaximized":true}""");

            var store = new SettingsStore(path);
            var loaded = store.Load();

            Assert.Equal(AppSettings.CurrentSchemaVersion, loaded.SchemaVersion);
            Assert.Equal("Wps", loaded.Engine);
            Assert.Equal(@"D:\旧输出", loaded.OutputDirectory);
            Assert.True(loaded.WindowMaximized);
        }
        finally { Directory.Delete(Path.GetDirectoryName(path)!, recursive: true); }
    }

    [Fact]
    public void 更高版本的未知字段保存后仍保留且不降级()
    {
        var path = TempPath();
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            File.WriteAllText(path, """{"schemaVersion":3,"engine":"Wps","futureFeature":{"a":1},"unknownText":"保留我"}""");
            var store = new SettingsStore(path);
            var loaded = store.Load();
            loaded.Engine = "MicrosoftWord";

            Assert.True(store.Save(loaded));
            var json = File.ReadAllText(path);
            using var parsed = System.Text.Json.JsonDocument.Parse(json);
            var root = parsed.RootElement;

            Assert.Equal(3, root.GetProperty("SchemaVersion").GetInt32());
            Assert.Equal(1, root.GetProperty("futureFeature").GetProperty("a").GetInt32());
            Assert.Equal("保留我", root.GetProperty("unknownText").GetString());
            Assert.Equal("MicrosoftWord", root.GetProperty("Engine").GetString());
        }
        finally { Directory.Delete(Path.GetDirectoryName(path)!, recursive: true); }
    }

    [Fact]
    public void 损坏文件先备份再允许写回且备份内容与原文件一致()
    {
        var path = TempPath();
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            const string broken = "{ 这不是 JSON";
            File.WriteAllText(path, broken);
            var store = new SettingsStore(path);
            var loaded = store.Load();
            loaded.Engine = "MicrosoftWord";

            Assert.True(store.Save(loaded));
            var backup = path + ".unreadable.bak";
            Assert.True(File.Exists(backup));
            Assert.Equal(broken, File.ReadAllText(backup));
            Assert.Equal("MicrosoftWord", new SettingsStore(path).Load().Engine);
        }
        finally { Directory.Delete(Path.GetDirectoryName(path)!, recursive: true); }
    }
}
