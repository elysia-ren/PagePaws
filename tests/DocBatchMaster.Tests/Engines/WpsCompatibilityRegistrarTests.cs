using DocBatchMaster.Engines.Com;
using Microsoft.Win32;

namespace DocBatchMaster.Tests.Engines;

/// <summary>
/// WPS 没开“第三方软件兼容”时，程序替用户补注册 Word.Application 的逻辑。
/// 用 HKCU 下一个临时键冒充 32 位视图的 Classes 根，测完删除，不碰真实注册。
/// </summary>
public sealed class WpsCompatibilityRegistrarTests : IDisposable
{
    private const string WordClsid = "{000209FF-0000-0000-C000-000000000046}";
    private readonly string _rootPath = $@"Software\PagePaws.Tests\{Guid.NewGuid():N}";
    private readonly RegistryKey _classes;

    public WpsCompatibilityRegistrarTests()
    {
        _classes = Registry.CurrentUser.CreateSubKey(_rootPath)!;
    }

    public void Dispose()
    {
        _classes.Dispose();
        Registry.CurrentUser.DeleteSubKeyTree(_rootPath, throwOnMissingSubKey: false);
    }

    private static string WpsPath
    {
        get
        {
            var path = Path.Combine(Path.GetTempPath(), $"PagePaws.TestWps{Guid.NewGuid():N}.exe");
            File.WriteAllBytes(path, []);
            return path;
        }
    }

    [Fact]
    public void WithoutWpsNothingIsWritten()
    {
        var result = WpsCompatibilityRegistrar.EnsureWpsRegistered(_classes, null);

        Assert.False(result.Usable);
        Assert.False(result.Changed);
        Assert.Null(_classes.OpenSubKey($@"CLSID\{WordClsid}"));
    }

    [Fact]
    public void MissingRegistrationIsCreatedPointingAtWps()
    {
        var wps = WpsPath;
        try
        {
            var result = WpsCompatibilityRegistrar.EnsureWpsRegistered(_classes, wps);

            Assert.True(result.Usable);
            Assert.True(result.Changed);
            Assert.Equal($"\"{wps}\" /Automation", WpsCompatibilityRegistrar.ReadLocalServer(_classes));
            Assert.Equal(WordClsid, _classes.OpenSubKey(@"Word.Application")!.GetValue("CLSID"));
            Assert.Equal("Word.Application.12", _classes.OpenSubKey(@"Word.Application\CurVer")!.GetValue(null));
            Assert.Equal(WordClsid, _classes.OpenSubKey(@"Word.Application.12\CLSID")!.GetValue(null));
            Assert.Equal("Word.Application", _classes.OpenSubKey($@"CLSID\{WordClsid}")!.GetValue("VersionIndependentProgID"));
        }
        finally { File.Delete(wps); }
    }

    [Fact]
    public void RealWordRegistrationIsNeverOverwritten()
    {
        const string word = @"C:\Program Files\Microsoft Office\Root\Office16\WINWORD.EXE /Automation";
        using (var key = _classes.CreateSubKey($@"CLSID\{WordClsid}\LocalServer32"))
            key.SetValue(null, word);

        var wps = WpsPath;
        try
        {
            var result = WpsCompatibilityRegistrar.EnsureWpsRegistered(_classes, wps);

            Assert.True(result.Usable);
            Assert.False(result.Changed);
            Assert.Equal(word, WpsCompatibilityRegistrar.ReadLocalServer(_classes));
            Assert.Null(_classes.OpenSubKey(@"Word.Application"));
        }
        finally { File.Delete(wps); }
    }

    [Fact]
    public void ExistingWpsRegistrationIsNotRewritten()
    {
        var wps = WpsPath;
        try
        {
            Assert.True(WpsCompatibilityRegistrar.EnsureWpsRegistered(_classes, wps).Changed);

            var again = WpsCompatibilityRegistrar.EnsureWpsRegistered(_classes, wps);

            Assert.True(again.Usable);
            Assert.False(again.Changed);
        }
        finally { File.Delete(wps); }
    }

    [Fact]
    public void NonexistentWpsPathIsReportedAndNotWritten()
    {
        var missing = Path.Combine(Path.GetTempPath(), $"missing-{Guid.NewGuid():N}.exe");

        var result = WpsCompatibilityRegistrar.EnsureWpsRegistered(_classes, missing);

        Assert.False(result.Usable);
        Assert.False(result.Changed);
        Assert.Contains("不存在", result.Message);
    }
}
