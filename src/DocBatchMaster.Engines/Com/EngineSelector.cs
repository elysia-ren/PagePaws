namespace DocBatchMaster.Engines.Com;

/// <summary>用户希望用哪个引擎。</summary>
public enum EnginePreference
{
    /// <summary>自动：只装了一家就用它；装了两家时先问用户一次，并记住选择。</summary>
    Auto,

    MicrosoftWord,

    Wps,
}

/// <summary>负责和引擎通信的进程该用哪种位数。注册表分 32 位和 64 位两个视图，不同位数能调到的引擎可能不同。</summary>
public enum EngineBitness
{
    /// <summary>64 位进程。</summary>
    X64,

    /// <summary>32 位进程。</summary>
    X86,
}

/// <summary>引擎选择的结果。</summary>
public sealed record EngineSelection
{
    /// <summary>选出了可用的引擎。</summary>
    public bool Found { get; init; }

    /// <summary>机器上装了两家，而用户还没选过：界面应该弹一次选择。</summary>
    public bool NeedsUserChoice { get; init; }

    /// <summary>能调到所选引擎的进程位数。只在 <see cref="Found"/> 时有意义。</summary>
    public EngineBitness Bitness { get; init; }

    /// <summary>所选引擎的可执行文件路径。只在 <see cref="Found"/> 时有意义。</summary>
    public string Server { get; init; } = string.Empty;

    public bool IsWps => EngineProbeResult.IsWpsServer(Server);

    public string Product => EngineProbeResult.NameOf(Server);
}

/// <summary>
/// 决定用哪个引擎、用哪种位数的进程去调它。
///
/// 这段逻辑只看注册表探测结果和用户的偏好，不启动任何进程，所以可以放心地做单元测试。
/// </summary>
public static class EngineSelector
{
    public static EngineSelection Select(EngineProbeResult probe, EnginePreference preference)
    {
        // 每种位数的视图里各是哪家引擎
        var wordIn64 = probe.Server64 is not null && !EngineProbeResult.IsWpsServer(probe.Server64);
        var wordIn32 = probe.Server32 is not null && !EngineProbeResult.IsWpsServer(probe.Server32);
        var wpsIn64 = EngineProbeResult.IsWpsServer(probe.Server64);
        var wpsIn32 = EngineProbeResult.IsWpsServer(probe.Server32);
        var hasWord = wordIn64 || wordIn32;
        var hasWps = wpsIn64 || wpsIn32;

        // 两种位数都能调到同一家时优先 64 位
        var word = wordIn64 ? Found(EngineBitness.X64, probe.Server64!) : wordIn32 ? Found(EngineBitness.X86, probe.Server32!) : null;
        var wps = wpsIn64 ? Found(EngineBitness.X64, probe.Server64!) : wpsIn32 ? Found(EngineBitness.X86, probe.Server32!) : null;

        return preference switch
        {
            EnginePreference.MicrosoftWord => word ?? NotFound(),
            EnginePreference.Wps => wps ?? NotFound(),

            // 自动：一家都没有，或者正好一家，都好办
            EnginePreference.Auto when !hasWord && !hasWps => NotFound(),
            EnginePreference.Auto when hasWord && !hasWps => word!,
            EnginePreference.Auto when hasWps && !hasWord => wps!,

            // 两家都有：得让用户选
            _ => new EngineSelection { Found = false, NeedsUserChoice = true },
        };
    }

    private static EngineSelection Found(EngineBitness bitness, string server)
        => new() { Found = true, Bitness = bitness, Server = server };

    private static EngineSelection NotFound() => new();
}
