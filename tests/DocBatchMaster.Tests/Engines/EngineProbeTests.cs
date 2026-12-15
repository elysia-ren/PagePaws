using DocBatchMaster.Engines.Com;
using Xunit.Abstractions;

namespace DocBatchMaster.Tests.Engines;

public sealed class EngineProbeTests(ITestOutputHelper output)
{
    [Fact]
    public void NeverThrowsAndItsDerivedFlagsAgreeWithWhatWasFound()
    {
        // 只读注册表，不启动任何进程。结论取决于机器装了什么，所以只断言不变式。
        var probe = EngineProbe.Detect();

        output.WriteLine($"64 位进程 → {EngineProbeResult.NameOf(probe.Server64)}；32 位进程 → {EngineProbeResult.NameOf(probe.Server32)}");
        output.WriteLine($"当前进程（{(IntPtr.Size == 8 ? "64" : "32")} 位）→ {EngineProbeResult.NameOf(probe.ServerForThisProcess)}");

        Assert.Equal(probe.ServerForThisProcess is not null, probe.Available);
        Assert.Equal(EngineProbeResult.IsWpsServer(probe.ServerForThisProcess), probe.IsWps);
        Assert.Equal(!probe.Available && probe.ServerForOtherBitness is not null, probe.NeedsOtherBitness);

        var other = probe.ServerForOtherBitness;
        Assert.Equal(
            probe.Available && other is not null && EngineProbeResult.IsWpsServer(other) != probe.IsWps,
            probe.OtherBitnessUsesAnotherEngine);
    }

    [Fact]
    public void AnswersForTheViewThatMatchesTheRunningProcess()
    {
        // 测试宿主可能是 64 位也可能是 32 位（dotnet test -a x64 / -a x86），探测结论始终对应自己这一位数的视图
        var probe = EngineProbe.Detect();

        Assert.Equal(IntPtr.Size == 8 ? probe.Server64 : probe.Server32, probe.ServerForThisProcess);
    }
}
