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
    /// <summary>当前这个进程会拿到的引擎；null 表示当前位数看不到任何引擎。</summary>
    public string? ServerForThisProcess => IntPtr.Size == 8 ? Server64 : Server32;

    /// <summary>当前进程能不能调到引擎。</summary>
    public bool Available => ServerForThisProcess is not null;

    /// <summary>当前进程会拿到的引擎是不是 WPS。</summary>
    public bool IsWps => IsWpsServer(ServerForThisProcess);

    /// <summary>当前进程看不到引擎，而 32 位进程能看到：应该提示用户改用 x86 版本。</summary>
    public bool NeedsOtherBitness => !Available && Server64 is not null;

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
        => new(ReadServer(RegistryView.Registry64), ReadServer(RegistryView.Registry32));

    /// <summary>读合并后的 HKCR（按用户的注册优先于按机器的注册），这正是 COM 激活时的查找结果。</summary>
    private static string? ReadServer(RegistryView view)
    {
        using var root = RegistryKey.OpenBaseKey(RegistryHive.ClassesRoot, view);
        using var key = root.OpenSubKey(LocalServerKey);
        return key?.GetValue(null) is string server && !string.IsNullOrWhiteSpace(server) ? server.Trim() : null;
    }
}
