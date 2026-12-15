using DocBatchMaster.Engines.Com;

namespace DocBatchMaster.Tests.Engines;

public sealed class EngineSelectorTests
{
    private const string Word64 = @"C:\Program Files\Microsoft Office\Root\Office16\WINWORD.EXE /Automation";
    private const string Wps86 = @"C:\Users\Someone\AppData\Local\Kingsoft\WPS Office\12.1.0.29690\office6\wps.exe /Automation";

    [Fact]
    public void WithOnlyOneEngineInstalledItJustUsesIt()
    {
        var word = EngineSelector.Select(new EngineProbeResult(Word64, null), EnginePreference.Auto);
        Assert.True(word.Found);
        Assert.Equal(EngineBitness.X64, word.Bitness);
        Assert.Equal("Microsoft Word", word.Product);

        var wps = EngineSelector.Select(new EngineProbeResult(null, Wps86), EnginePreference.Auto);
        Assert.True(wps.Found);
        Assert.Equal(EngineBitness.X86, wps.Bitness);
        Assert.Equal("WPS Writer", wps.Product);
        Assert.True(wps.IsWps);
    }

    [Fact]
    public void Prefers64BitWhenBothBitnessesReachTheSameEngine()
    {
        var selection = EngineSelector.Select(new EngineProbeResult(Wps86, Wps86), EnginePreference.Auto);

        Assert.Equal(EngineBitness.X64, selection.Bitness);
    }

    [Fact]
    public void WithBothEnginesInstalledItAsksTheUserOnce()
    {
        var selection = EngineSelector.Select(new EngineProbeResult(Word64, Wps86), EnginePreference.Auto);

        Assert.False(selection.Found);
        Assert.True(selection.NeedsUserChoice);
    }

    [Fact]
    public void HonoursAnExplicitChoiceByPickingTheBitnessThatReachesThatEngine()
    {
        // 这台开发机的实际情形：64 位视图是微软 Word，32 位视图是 WPS
        var probe = new EngineProbeResult(Word64, Wps86);

        var word = EngineSelector.Select(probe, EnginePreference.MicrosoftWord);
        var wps = EngineSelector.Select(probe, EnginePreference.Wps);

        Assert.Equal((EngineBitness.X64, "Microsoft Word"), (word.Bitness, word.Product));
        Assert.Equal((EngineBitness.X86, "WPS Writer"), (wps.Bitness, wps.Product));
        Assert.False(word.NeedsUserChoice);
        Assert.False(wps.NeedsUserChoice);
    }

    [Fact]
    public void SaysSoWhenTheChosenEngineIsNotInstalled()
    {
        var selection = EngineSelector.Select(new EngineProbeResult(Word64, null), EnginePreference.Wps);

        Assert.False(selection.Found);
        Assert.False(selection.NeedsUserChoice);
    }

    [Fact]
    public void ReportsNothingWhenNoEngineIsInstalled()
    {
        var selection = EngineSelector.Select(new EngineProbeResult(null, null), EnginePreference.Auto);

        Assert.False(selection.Found);
        Assert.False(selection.NeedsUserChoice);
        Assert.Equal("无", selection.Product);
    }
}
