using Microsoft.Win32;

namespace DocBatchMaster.Engines.Com;

/// <summary>
/// 引擎探测结果：两种位数的进程各自会拿到哪个引擎。
///
/// 为什么位数重要：WPS 和微软 Word 用的是同一个 COM 类（Word.Application），
/// 而注册表分成 32 位和 64 位两个视图，两家各注册在哪里，决定了哪种位数的进程会调到谁。
/// </summary>
/// <param name="Server64">64 位进程激活 Word.Application 时会启动的程序。</param>
/// <param name="Server32">32 位进程激活 Word.Application 时会启动的程序。</param>
public sealed record EngineProbeResult(string? Server64, string? Server32)
{
    /// <summary>
    /// 机器上装了 WPS，但它没有把 Word.Application 注册成 COM 自动化接口（通常是没开启“第三方软件兼容”）。
    /// 此时不能笼统地说“未找到可用的文档引擎”，应直接引导去开启。
    /// </summary>
    public bool WpsInstalledButNotCompatible { get; init; }

    /// <summary>查出 WPS 可执行文件的路径（用于提示/定位）；没找到时为 null。</summary>
    public string? WpsExecutablePath { get; init; }

    /// <summary>当前这个进程会拿到的引擎；null 表示当前位数看不到任何引擎。</summary>
    public string? ServerForThisProcess => IntPtr.Size == 8 ? Server64 : Server32;

    /// <summary>当前进程能不能调到引擎。</summary>
    public bool Available => ServerForThisProcess is not null;

    /// <summary>当前进程会拿到的引擎是不是 WPS。</summary>
    public bool IsWps => IsWpsServer(ServerForThisProcess);

    /// <summary>当前进程看不到引擎，而另一种位数能看到。</summary>
    public bool NeedsOtherBitness => !Available && ServerForOtherBitness is not null;

    /// <summary>另一种位数的版本会拿到的引擎。</summary>
    public string? ServerForOtherBitness => IntPtr.Size == 8 ? Server32 : Server64;

    /// <summary>两种位数的版本拿到的引擎不是同一家：装了两个引擎，用户想换引擎只能换程序版本。</summary>
    public bool OtherBitnessUsesAnotherEngine =>
        ServerForThisProcess is not null
        && ServerForOtherBitness is not null
        && IsWpsServer(ServerForOtherBitness) != IsWps;

    public static bool IsWpsServer(string? server)
        => server?.Contains("wps.exe", StringComparison.OrdinalIgnoreCase) == true;

    public static string NameOf(string? server)
        => string.IsNullOrWhiteSpace(server) ? "无" : IsWpsServer(server) ? "WPS Writer" : "Microsoft Word";
}

/// <summary>不启动任何进程，只查注册表，判断文档引擎在不在、分别是哪一家。</summary>
public static class EngineProbe
{
    /// <summary>Word.Application 这个 ProgID 对应的 CLSID，WPS 和微软 Word 用的是同一个。</summary>
    private const string LocalServerKey = @"CLSID\{000209FF-0000-0000-C000-000000000046}\LocalServer32";

    public static EngineProbeResult Detect()
    {
        var result = new EngineProbeResult(ReadServer(RegistryView.Registry64), ReadServer(RegistryView.Registry32));
        if (result.Server64 is null && result.Server32 is null)
        {
            var wps = FindWpsExecutable();
            if (wps is not null) return result with { WpsInstalledButNotCompatible = true, WpsExecutablePath = wps };
        }
        return result;
    }

    /// <summary>
    /// 查找已安装的 WPS Writer 可执行文件。只查常见安装位置与注册表里的安装根目录，不启动任何进程。
    /// </summary>
    public static string? FindWpsExecutable()
    {
        var candidates = new List<string>();
        try
        {
            using var key = Registry.CurrentUser.OpenSubKey(@"SOFTWARE\Kingsoft\Office\6.0\Common");
            if (key?.GetValue("InstallRoot") is string root && !string.IsNullOrWhiteSpace(root))
                candidates.Add(Path.Combine(root, "office6", "wps.exe"));
        }
        catch (Exception ex) when (ex is System.Security.SecurityException or UnauthorizedAccessException or IOException) { }
        try
        {
            using var key = Registry.LocalMachine.OpenSubKey(@"SOFTWARE\WOW6432Node\Kingsoft\Office\6.0\Common");
            if (key?.GetValue("InstallRoot") is string root && !string.IsNullOrWhiteSpace(root))
                candidates.Add(Path.Combine(root, "office6", "wps.exe"));
        }
        catch (Exception ex) when (ex is System.Security.SecurityException or UnauthorizedAccessException or IOException) { }
        foreach (var baseDir in new[] { Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "Kingsoft", "WPS Office"),
                                        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), "Kingsoft", "WPS Office"),
                                        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86), "Kingsoft", "WPS Office") })
        {
            try
            {
                if (!Directory.Exists(baseDir)) continue;
                foreach (var version in Directory.EnumerateDirectories(baseDir))
                    candidates.Add(Path.Combine(version, "office6", "wps.exe"));
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException) { }
        }
        return candidates.FirstOrDefault(File.Exists);
    }

    /// <summary>读合并后的 HKCR（按用户的注册优先于按机器的注册），这正是 COM 激活时的查找结果。</summary>
    private static string? ReadServer(RegistryView view)
    {
        using var root = RegistryKey.OpenBaseKey(RegistryHive.ClassesRoot, view);
        using var key = root.OpenSubKey(LocalServerKey);
        return key?.GetValue(null) is string server && !string.IsNullOrWhiteSpace(server) ? server.Trim() : null;
    }
}
