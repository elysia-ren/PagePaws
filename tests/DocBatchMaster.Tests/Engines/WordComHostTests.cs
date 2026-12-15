using System.Runtime.InteropServices;
using DocBatchMaster.Engines.Com;
using DocBatchMaster.Tests.Support;

namespace DocBatchMaster.Tests.Engines;

/// <summary>
/// 宿主的失败路径测试。全部用一个"一启动就报错"的假引擎，不会真的拉起 WPS 或 Word。
/// 真引擎的行为在开发计划 M1.2 里实测。
/// </summary>
public sealed class WordComHostTests
{
    /// <summary>COM 的"类没有注册"（REGDB_E_CLASSNOTREG）：机器上没有可用的文档引擎时就是它。</summary>
    private const int ClassNotRegistered = unchecked((int)0x80040154);

    /// <summary>记录激活次数，并让每次激活都失败。</summary>
    private sealed class BrokenEngine
    {
        public int Activations { get; private set; }

        public WordComHost CreateHost(TimeSpan? timeout = null) => new(timeout, () =>
        {
            Activations++;
            throw new COMException("类没有注册", ClassNotRegistered);
        });    }

    [Fact]
    public async Task TheEngineIsNotStartedUntilTheFirstCall()
    {
        var engine = new BrokenEngine();
        using var host = engine.CreateHost();

        await Task.Delay(100);

        Assert.Equal(0, engine.Activations);
        Assert.Null(host.Engine);
    }

    [Fact]
    public async Task ACancelledCallDoesNotStartTheEngineEither()
    {
        var engine = new BrokenEngine();
        using var host = engine.CreateHost();

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => host.GetEngineInfoAsync(new CancellationToken(canceled: true)));

        Assert.Equal(0, engine.Activations);
    }

    [Fact]
    public async Task AFailureToStartIsReportedToTheCallerInsteadOfCrashing()
    {
        var engine = new BrokenEngine();
        using var host = engine.CreateHost();

        var error = await Assert.ThrowsAsync<EngineUnavailableException>(() => host.GetEngineInfoAsync());

        Assert.IsAssignableFrom<COMException>(error.InnerException);
        // 提示语按进程位数而不同，但都是可以直接给用户看的一句话
        Assert.Contains("文档引擎", error.Message);
        Assert.False(string.IsNullOrWhiteSpace(error.Message));
        Assert.Null(host.Engine);
    }

    [Fact]
    public async Task EveryQueuedCallGetsAnAnswerNoneOfThemHangs()
    {
        var engine = new BrokenEngine();
        using var host = engine.CreateHost();
        var calls = Enumerable.Range(0, 8).Select(_ => host.GetEngineInfoAsync()).ToArray();

        var outcomes = await Task.WhenAll(calls.Select(async call =>
        {
            try { await call; return "ok"; }
            catch (EngineUnavailableException) { return "unavailable"; }
        })).WaitAsync(TimeSpan.FromSeconds(10));

        Assert.Equal(8, outcomes.Length);
        Assert.All(outcomes, o => Assert.Equal("unavailable", o));
    }

    [Fact]
    public async Task AfterDisposeCallsFailImmediatelyWithObjectDisposed()
    {
        var engine = new BrokenEngine();
        var host = engine.CreateHost();
        host.Dispose();
        host.Dispose();     // 重复释放不会出事

        await Assert.ThrowsAsync<ObjectDisposedException>(() => host.GetEngineInfoAsync());
    }

    [Fact]
    public async Task DisposingWhileACallIsQueuedStillCompletesThatCall()
    {
        var engine = new BrokenEngine();
        var host = engine.CreateHost();
        var call = host.GetEngineInfoAsync();

        host.Dispose();

        var finished = await Task.WhenAny(call, Task.Delay(TimeSpan.FromSeconds(10)));
        Assert.Same(call, finished);
        Assert.True(call.IsCompleted);
    }

    [Fact]
    public async Task DisposingAHostThatWasNeverUsedReturnsQuickly()
    {
        var engine = new BrokenEngine();
        var host = engine.CreateHost();

        host.Dispose();

        Assert.Equal(0, engine.Activations);
    }
}
