using System.Text;
using System.Text.Json;
using DocBatchMaster.Core;
using DocBatchMaster.Core.Interfaces;
using DocBatchMaster.Engines.Com;
using DocBatchMaster.Engines.Hosting;
using DocBatchMaster.Engines.Processors.DocEngine;
using DocBatchMaster.Engines.Processors.Formatting;
using DocBatchMaster.Tests.Engines;
using DocBatchMaster.Tests.Support;

namespace DocBatchMaster.Tests.Hosting;

[Collection("Engine")]
public sealed class EngineHostTests
{
    private static readonly string HostX64 = EngineHostLocator.Find(EngineBitness.X64)!;
    private static readonly string HostX86 = EngineHostLocator.Find(EngineBitness.X86)!;

    private static FileContext Context(string workingPath) => new()
    {
        OriginalPath = workingPath,
        WorkingPath = workingPath,
        OutputDirectory = Path.GetDirectoryName(workingPath)!,
    };

    // ---------- 协议与定位 ----------

    [Fact]
    public void Protocol_SerializesAndDeserializesCamelCaseWithChineseText()
    {
        var request = new EngineHostRequest
        {
            Id = 7,
            Op = "execute",
            Processor = "word.deep_replace",
            File = @"C:\输入\文档.docx",
            Options = JsonSerializer.SerializeToElement(new { findText = "甲", replaceText = "乙" }),
        };

        var json = EngineHostJson.Serialize(request);
        var roundTrip = EngineHostJson.Deserialize<EngineHostRequest>(json)!;

        Assert.Contains("\"id\":7", json);
        Assert.Contains("word.deep_replace", json);
        Assert.Contains("甲", json);
        Assert.Equal(7, roundTrip.Id);
        Assert.Equal("execute", roundTrip.Op);
        Assert.Equal(@"C:\输入\文档.docx", roundTrip.File);
        Assert.Equal("甲", roundTrip.Options!.Value.GetProperty("findText").GetString());
    }

    [Fact]
    public void Protocol_RoundTripsResponsesAndErrorFields()
    {
        var response = new EngineHostResponse
        {
            Id = 3,
            Type = "error",
            Ok = false,
            Error = "引擎不可用",
        };

        var roundTrip = EngineHostJson.Deserialize<EngineHostResponse>(EngineHostJson.Serialize(response))!;

        Assert.Equal(3, roundTrip.Id);
        Assert.Equal("error", roundTrip.Type);
        Assert.False(roundTrip.Ok);
        Assert.Equal("引擎不可用", roundTrip.Error);
    }

    [Fact]
    public void Locator_FindsBothEngineHostExecutables()
    {
        Assert.True(File.Exists(HostX64), HostX64);
        Assert.True(File.Exists(HostX86), HostX86);
        Assert.EndsWith("EngineHost.x64.exe", HostX64, StringComparison.OrdinalIgnoreCase);
        Assert.EndsWith("EngineHost.x86.exe", HostX86, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public async Task Client_MissingExecutableThrowsClearException()
    {
        using var client = new EngineHostClient(Path.Combine(Path.GetTempPath(), "no-such-EngineHost.exe"));

        var error = await Assert.ThrowsAsync<EngineHostException>(() => client.GetEngineInfoAsync());

        Assert.Contains("找不到文档引擎宿主程序", error.Message);
    }

    [Fact]
    public async Task Client_InvalidProcessorIdGetsErrorFromHost()
    {
        using var client = new EngineHostClient(HostX64);
        using var folder = new TempFolder().Create();
        var path = RepoFixtures.Copy("basic.docx", folder.Folder("src"));

        var error = await Assert.ThrowsAsync<EngineHostException>(() =>
            client.ExecuteAsync("no.such.processor", typeof(ToPdfOptions), new ToPdfOptions(), Context(path)));

        Assert.Contains("未知处理器", error.Message);
    }

    // ---------- 引擎选择四种情形（伪造探测结果）----------

    [Fact]
    public void Router_NoEngineMeansRoute1Unavailable()
    {
        using var router = new EngineHostRouter(probe: () => new EngineProbeResult(null, null));

        Assert.False(router.TryGetUsableEngine(out _, out var reason));
        Assert.Contains("未找到可用的文档引擎", reason);
    }

    [Fact]
    public void Router_WpsInstalledButNotCompatibleExplainsInsteadOfSayingNoEngine()
    {
        var probe = new EngineProbeResult(null, null) { WpsInstalledButNotCompatible = true, WpsExecutablePath = @"C:\WPS\wps.exe" };
        using var router = new EngineHostRouter(probe: () => probe);

        Assert.False(router.TryGetUsableEngine(out _, out var reason));
        // 本机装了 WPS（开发机就有）：自动注册成功的话这一句就不会出现；
        // 注册不了时才给出 WPS 配置工具的引导，而不是笼统的“未找到引擎”。
        Assert.True(
            reason.Contains("WPS") && (reason.Contains("兼容") || reason.Contains("注册")),
            reason);
        Assert.DoesNotContain("未找到可用的文档引擎", reason);
    }

    [Fact]
    public void Router_SingleWordUsesX64Host()
    {
        using var router = new EngineHostRouter(probe: () => new EngineProbeResult(@"C:\Word\WINWORD.EXE", null))
        {
            Preference = EnginePreference.Auto,
        };

        Assert.True(router.TryGetUsableEngine(out var selection, out var reason), reason);
        Assert.Equal("Microsoft Word", selection.Product);
        Assert.Equal(EngineBitness.X64, selection.Bitness);
    }

    [Fact]
    public void Router_SingleWpsUsesX86Host()
    {
        using var router = new EngineHostRouter(probe: () => new EngineProbeResult(null, @"C:\WPS\wps.exe"))
        {
            Preference = EnginePreference.Auto,
        };

        Assert.True(router.TryGetUsableEngine(out var selection, out var reason), reason);
        Assert.Equal("WPS Writer", selection.Product);
        Assert.Equal(EngineBitness.X86, selection.Bitness);
    }

    [Fact]
    public void Router_BothEnginesAutoRequiresChoiceAndSwitchingPreferenceWorks()
    {
        var probe = new EngineProbeResult(@"C:\Word\WINWORD.EXE", @"C:\WPS\wps.exe");
        using var router = new EngineHostRouter(probe: () => probe)
        {
            Preference = EnginePreference.Auto,
        };

        Assert.False(router.TryGetUsableEngine(out var choice, out var reason));
        Assert.True(choice.NeedsUserChoice);
        Assert.Contains("选择", reason);

        router.Preference = EnginePreference.MicrosoftWord;
        Assert.True(router.TryGetUsableEngine(out var word, out _));
        Assert.Equal(EngineBitness.X64, word.Bitness);

        router.Preference = EnginePreference.Wps;
        Assert.True(router.TryGetUsableEngine(out var wps, out _));
        Assert.Equal(EngineBitness.X86, wps.Bitness);
    }

    // ---------- 真实宿主进程 ----------

    [Fact]
    public async Task X64Host_StartsMicrosoftWord()
    {
        using var client = new EngineHostClient(HostX64);

        var info = await client.GetEngineInfoAsync();

        Assert.Contains("Microsoft Word", info.Product);
        Assert.False(string.IsNullOrWhiteSpace(info.Version));
    }

    [Fact]
    public async Task X86Host_StartsWpsWriter()
    {
        using var client = new EngineHostClient(HostX86);

        var info = await client.GetEngineInfoAsync();

        Assert.Contains("WPS", info.Product);
        Assert.False(string.IsNullOrWhiteSpace(info.Version));
    }

    [Fact]
    public async Task Router_ExecutesDeepReplaceThroughWordHostAndToPdfThroughWpsHost()
    {
        using var folder = new TempFolder().Create();
        using var router = new EngineHostRouter();
        var metadataHost = new WordComHost();
        try
        {
            // x64 宿主 → Word
            router.Preference = EnginePreference.MicrosoftWord;
            var docs = Path.Combine(folder.FullPath, "word");
            var wordFile = RepoFixtures.Copy("basic.docx", docs);
            var deep = new RemoteEngineProcessor(new WordDeepReplaceProcessor(metadataHost), router);
            var deepResult = await deep.ExecuteAsync(
                new ReplaceOptions { FindText = "ALPHA_", ReplaceText = "BETA_" }, Context(wordFile), CancellationToken.None);
            Assert.True(deepResult.IsSuccess, deepResult.Message);
            Assert.Contains("BETA_BODY_TOKEN", OpenXmlTestDocs.BodyText(wordFile));

            // x86 宿主 → WPS
            router.Preference = EnginePreference.Wps;
            var wpsDocs = Path.Combine(folder.FullPath, "wps");
            var wpsFile = RepoFixtures.Copy("basic.docx", wpsDocs);
            var pdf = new RemoteEngineProcessor(new WordToPdfProcessor(metadataHost), router);
            var pdfResult = await pdf.ExecuteAsync(new ToPdfOptions(), Context(wpsFile), CancellationToken.None);
            Assert.True(pdfResult.IsSuccess, pdfResult.Message);
            Assert.NotNull(pdfResult.OutputFilePath);
            Assert.True(File.Exists(pdfResult.OutputFilePath));
            using (var parsedPdf = UglyToad.PdfPig.PdfDocument.Open(pdfResult.OutputFilePath!))
            {
                Assert.True(parsedPdf.NumberOfPages >= 1, "PDF 没有页面");
                Assert.False(string.IsNullOrWhiteSpace(string.Join("\n", parsedPdf.GetPages().Select(p => p.Text))), "PDF 没有可读文本");
            }
        }
        finally
        {
            metadataHost.Dispose();
        }
    }

    [Fact]
    public async Task Client_HostKilledBetweenCallsRestartsTransparently()
    {
        using var folder = new TempFolder().Create();
        using var client = new EngineHostClient(HostX64);
        var path = RepoFixtures.Copy("basic.docx", folder.Folder("src"));

        // 先让宿主真正启动（启动引擎）
        var info = await client.GetEngineInfoAsync();
        var hostPid = client.HostProcessId;
        Assert.NotNull(hostPid);

        System.Diagnostics.Process.GetProcessById(hostPid!.Value).Kill(entireProcessTree: true);
        await Task.Delay(500);

        // 空闲时宿主被杀：下一次调用自动重启宿主并成功
        var result = await client.ExecuteAsync("word.to_pdf", typeof(ToPdfOptions), new ToPdfOptions(), Context(path));

        Assert.True(result.IsSuccess, result.Message);
        Assert.NotNull(result.OutputFilePath);
        Assert.True(File.Exists(result.OutputFilePath));
        Assert.NotEqual(hostPid, client.HostProcessId);
    }

    [Fact]
    public async Task Client_HostKilledDuringRequestGivesClearErrorAndNextCallRestartsHost()
    {
        using var folder = new TempFolder().Create();
        using var client = new EngineHostClient(HostX64);
        var path = Path.Combine(folder.FullPath, "big.docx");
        OpenXmlTestDocs.Create(path, d =>
        {
            for (var i = 0; i < 500; i++)
                OpenXmlTestDocs.AddParagraph(d, $"第{i}段 ALPHA_TOKEN 一些正文。");
        });

        // 先启动宿主与引擎
        await client.GetEngineInfoAsync();
        var hostPid = client.HostProcessId!.Value;

        var requestWritten = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
        client.RequestWritten += _ => requestWritten.TrySetResult(true);
        var inflight = client.ExecuteAsync(
            "word.deep_replace",
            typeof(DocBatchMaster.Engines.Processors.DocEngine.ReplaceOptions),
            new DocBatchMaster.Engines.Processors.DocEngine.ReplaceOptions { FindText = "ALPHA_TOKEN", ReplaceText = "BETA_TOKEN" },
            Context(path));
        await requestWritten.Task.WaitAsync(TimeSpan.FromSeconds(10));
        System.Diagnostics.Process.GetProcessById(hostPid).Kill(entireProcessTree: true);

        var error = await Assert.ThrowsAsync<EngineHostException>(() => inflight);
        Assert.Contains("文档引擎宿主进程已退出", error.Message);

        // 下一次调用重新启动宿主并成功
        var result = await client.ExecuteAsync(
            "word.deep_replace",
            typeof(DocBatchMaster.Engines.Processors.DocEngine.ReplaceOptions),
            new DocBatchMaster.Engines.Processors.DocEngine.ReplaceOptions { FindText = "ALPHA_TOKEN", ReplaceText = "BETA_TOKEN" },
            Context(path));

        Assert.True(result.IsSuccess, result.Message);
        Assert.NotEqual(hostPid, client.HostProcessId);
        Assert.Contains("BETA_TOKEN", OpenXmlTestDocs.BodyText(path));
    }

    [Fact]
    public void Router_LaneForFileIsStableAcrossManyPathsBeyondAnyCacheLimit()
    {
        using var router = new EngineHostRouter { Lanes = 4 };
        var paths = Enumerable.Range(0, 10_000).Select(i => $@"C:\输入\组{i % 7}\doc_{i}.docx").ToList();
        var first = paths.Select(router.LaneForFile).ToList();
        // 再查一遍：即使中间插入了远超 4096 的其它路径，也不能改变已有文件的通道。
        _ = Enumerable.Range(0, 10_000).Select(i => router.LaneForFile($@"D:\其它\other_{i}.docx")).ToList();
        var second = paths.Select(router.LaneForFile).ToList();

        Assert.Equal(first, second);
        Assert.All(first, lane => Assert.InRange(lane, 0, 3));
        Assert.True(first.Distinct().Count() > 1, "哈希应把文件分散到多条通道");
    }

    [Fact]
    public void Router_SingleLaneAlwaysUsesLaneZero()
    {
        using var router = new EngineHostRouter();
        Assert.Equal(0, router.LaneForFile(@"C:\a\b.docx"));
    }

    [Fact]
    public async Task Client_CancelDuringRequestWaitsForHostInsteadOfReportingTooEarly()
    {
        using var folder = new TempFolder().Create();
        using var client = new EngineHostClient(HostX64);
        var path = Path.Combine(folder.FullPath, "big.docx");
        OpenXmlTestDocs.Create(path, d =>
        {
            for (var i = 0; i < 800; i++)
                OpenXmlTestDocs.AddParagraph(d, $"第{i}段 ALPHA_TOKEN 一些正文。");
        });

        await client.GetEngineInfoAsync();
        using var cts = new CancellationTokenSource();
        var requestWritten = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
        client.RequestWritten += _ => requestWritten.TrySetResult(true);
        var inflight = client.ExecuteAsync(
            "word.deep_replace",
            typeof(DocBatchMaster.Engines.Processors.DocEngine.ReplaceOptions),
            new DocBatchMaster.Engines.Processors.DocEngine.ReplaceOptions { FindText = "ALPHA_TOKEN", ReplaceText = "BETA_TOKEN" },
            Context(path), cts.Token);
        await requestWritten.Task.WaitAsync(TimeSpan.FromSeconds(10));
        cts.Cancel();

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => inflight);

        // 客户端只在宿主确认（或超时）后才返回；此时宿主仍能继续处理下一个请求。
        var next = await client.ExecuteAsync(
            "word.deep_replace",
            typeof(DocBatchMaster.Engines.Processors.DocEngine.ReplaceOptions),
            new DocBatchMaster.Engines.Processors.DocEngine.ReplaceOptions { FindText = "BETA_TOKEN", ReplaceText = "GAMMA_TOKEN" },
            Context(path));
        Assert.True(next.IsSuccess, next.Message);
    }

    [Fact]
    public async Task Client_TimeoutAfterCancelLeavesNoPendingRequest()
    {
        using var folder = new TempFolder().Create();
        using var client = new EngineHostClient(HostX64);
        var path = RepoFixtures.Copy("basic.docx", folder.Folder("src"));
        await client.GetEngineInfoAsync();
        var previousTimeout = EngineHostClient.CancelSettleTimeout;
        EngineHostClient.CancelSettleTimeout = TimeSpan.FromMilliseconds(200);
        try
        {
            using var cts = new CancellationTokenSource();
            var requestWritten = new TaskCompletionSource<bool>(TaskCreationOptions.RunContinuationsAsynchronously);
            client.RequestWritten += _ => requestWritten.TrySetResult(true);
            var inflight = client.ExecuteAsync(
                "word.to_pdf", typeof(ToPdfOptions), new ToPdfOptions(), Context(path), cts.Token);
            await requestWritten.Task.WaitAsync(TimeSpan.FromSeconds(10));
            cts.Cancel();

            await Assert.ThrowsAnyAsync<OperationCanceledException>(() => inflight);
            Assert.Equal(0, client.PendingRequestCount);
        }
        finally
        {
            EngineHostClient.CancelSettleTimeout = previousTimeout;
        }
    }

    [Fact]
    public async Task Client_EngineInfoCancellationLeavesNoPendingRequest()
    {
        using var client = new EngineHostClient(HostX64);
        await client.GetEngineInfoAsync();
        using var cts = new CancellationTokenSource();
        cts.Cancel();

        await Assert.ThrowsAnyAsync<OperationCanceledException>(() => client.GetEngineInfoAsync(cts.Token));

        Assert.Equal(0, client.PendingRequestCount);
    }
}
