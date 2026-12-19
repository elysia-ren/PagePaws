using Microsoft.Win32;

namespace DocBatchMaster.Engines.Com;

/// <summary>
/// WPS 装了、但没开“第三方软件兼容”时，它不会把 <c>Word.Application</c> 这个 COM 自动化接口注册出来，
/// 普通用户很难自己找到那个开关。这里照着 WPS 开启兼容后自己写的那套注册（当前用户、32 位视图）
/// 替用户补上：只写 HKCU，不改系统级注册，也不需要管理员权限。
///
/// 安全边界：
/// <list type="bullet">
/// <item>只在 32 位视图里没有可用的 <c>Word.Application</c> 时动手；Microsoft Word 的注册永远不会被覆盖。</item>
/// <item>已有的不是 WPS 的注册（真实 Word 或其它自动化服务器）一律不改，只报告。</item>
/// <item>只写注册表，不启动 WPS；调用方写完后重新探测即可。</item>
/// </list>
/// </summary>
public static class WpsCompatibilityRegistrar
{
    /// <summary>Word.Application 的 CLSID，WPS 和 Microsoft Word 共用。</summary>
    internal const string WordClsid = "{000209FF-0000-0000-C000-000000000046}";

    /// <summary>WPS 开启兼容后写进 ProgID 的版本曲线（开发机上实测为 12）。</summary>
    private const string WpsCurVer = "Word.Application.12";

    /// <summary>注册结果：给日志和界面用的说明。</summary>
    /// <param name="Usable">注册后 32 位视图里是否已有可用的引擎（WPS 或别的）。</param>
    /// <param name="Changed">这次是否真的写了注册表。</param>
    /// <param name="Message">一句中文说明。</param>
    public sealed record RegistrationResult(bool Usable, bool Changed, string Message);

    /// <summary>
    /// 确保 32 位视图里的 Word.Application 指向已安装的 WPS Writer。
    /// 找不到 WPS、或已有别的引擎注册时什么都不改。
    /// </summary>
    public static RegistrationResult EnsureWpsRegistered(string? wpsExecutable = null)
    {
        using var classes32 = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, RegistryView.Registry32)
            .OpenSubKey(@"Software\Classes", writable: true);
        if (classes32 is null)
            return new(false, false, "无法打开当前用户的注册表 Classes 项（32 位视图）");
        return EnsureWpsRegistered(classes32, wpsExecutable ?? EngineProbe.FindWpsExecutable());
    }

    /// <summary>可测试的核心：在给定的 Classes 根（32 位视图）上做检查与写入。</summary>
    internal static RegistrationResult EnsureWpsRegistered(RegistryKey classes32, string? wpsExecutable)
    {
        if (wpsExecutable is null)
            return new(false, false, "未找到已安装的 WPS Writer");
        if (!File.Exists(wpsExecutable))
            return new(false, false, $"WPS Writer 路径不存在：{wpsExecutable}");

        var existing = ReadLocalServer(classes32);
        if (existing is not null && !EngineProbeResult.IsWpsServer(existing))
            return new(true, false, $"32 位视图已有其它文档引擎注册（{existing}），不改动");

        var server = $"\"{wpsExecutable}\" /Automation";
        var changed = existing is null || !string.Equals(existing, server, StringComparison.OrdinalIgnoreCase);

        using var clsid = classes32.CreateSubKey($@"CLSID\{WordClsid}", writable: true)
            ?? throw new InvalidOperationException("无法创建 Word.Application 的 CLSID 注册项");
        if (changed)
        {
            clsid.SetValue(null, "Microsoft Word Application", RegistryValueKind.String);
            using (var handler = clsid.CreateSubKey("InprocHandler32"))
                handler.SetValue(null, "ole32.dll", RegistryValueKind.String);
            using (var localServer = clsid.CreateSubKey("LocalServer32"))
            {
                // WPS 自己同时写默认值和名为 LocalServer32 的多字符串值，这里保持一致。
                localServer.SetValue(null, server, RegistryValueKind.String);
                localServer.SetValue("LocalServer32", new[] { server }, RegistryValueKind.MultiString);
            }
            clsid.SetValue("ProgID", WpsCurVer, RegistryValueKind.String);
            clsid.SetValue("VersionIndependentProgID", "Word.Application", RegistryValueKind.String);
        }

        // ProgID 也要能解析到同一个 CLSID，否则 new Word.Application() 按名字找不到类。
        using (var progId = classes32.CreateSubKey(@"Word.Application", writable: true))
            progId.SetValue("CLSID", WordClsid, RegistryValueKind.String);
        using (var curVer = classes32.CreateSubKey(@"Word.Application\CurVer", writable: true))
            curVer.SetValue(null, WpsCurVer, RegistryValueKind.String);
        using (var versioned = classes32.CreateSubKey($@"{WpsCurVer}\CLSID", writable: true))
            versioned.SetValue(null, WordClsid, RegistryValueKind.String);

        return new(true, changed,
            changed ? $"已为 WPS Writer 注册 Word.Application 自动化接口：{wpsExecutable}"
                    : "WPS Writer 的 Word.Application 注册已存在，无需改动");
    }

    /// <summary>读 32 位视图里 Word.Application 当前的 LocalServer32（没有则为 null）。</summary>
    internal static string? ReadLocalServer(RegistryKey classes32)
    {
        using var key = classes32.OpenSubKey($@"CLSID\{WordClsid}\LocalServer32");
        return key?.GetValue(null) is string server && !string.IsNullOrWhiteSpace(server) ? server.Trim() : null;
    }
}
