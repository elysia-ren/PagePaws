using System.Diagnostics;
using System.Text;
using DocBatchMaster.Core;
using DocBatchMaster.Engines.Com;
using DocBatchMaster.Engines.Hosting;
using DocBatchMaster.Engines.Processors.DocEngine;
using DocBatchMaster.Tests.Engines;
using DocBatchMaster.Tests.Support;

namespace DocBatchMaster.Tests.Stability;

/// <summary>M5.2 稳定性检查：默认跳过；设置 DBM_RUN_STABILITY=1 后跑 500 文档 × 3 轮。</summary>
[Collection("Engine")]
public sealed class StabilityTests(EngineTestFixture engine)
{
    private sealed record Metrics(long WorkingSet, int Handles);

    private static FileContext Context(string path) => new()
    {
        OriginalPath = path,
        WorkingPath = path,
        OutputDirectory = Path.GetDirectoryName(path)!,
    };

    private static Metrics ReadMetrics(int processId)
    {
        using var process = Process.GetProcessById(processId);
        process.Refresh();
        return new Metrics(process.WorkingSet64, process.HandleCount);
    }

    [Fact]
    public async Task FiveHundredDocumentsForThreeRoundsThroughEngineHost()
    {
        if (Environment.GetEnvironmentVariable("DBM_RUN_STABILITY") != "1") return;
        if (!engine.Available) return;

        var hostExe = EngineHostLocator.Find(EngineBitness.X64);
        Assert.NotNull(hostExe);
        using var folder = new TempFolder().Create();
        var source = Path.Combine(folder.FullPath, "source.docx");
        OpenXmlTestDocs.Create(source, d =>
        {
            OpenXmlTestDocs.AddParagraph(d, "稳定测试 ", "ALPHA_TOKEN", " 正文内容。");
        });

        var wordBefore = Process.GetProcessesByName("WINWORD").Select(p => p.Id).ToHashSet();
        using var client = new EngineHostClient(hostExe!);
        var info = await client.GetEngineInfoAsync();
        var enginePid = info.ProcessId;
        Assert.True(enginePid > 0, "没有拿到引擎进程 id");

        var report = new StringBuilder();
        report.AppendLine("| 轮次 | 耗时 | 成功/总数 | 宿主工作集(前后 MB) | 宿主句柄(前后) | 引擎工作集峰值 MB | 引擎句柄峰值 | 引擎重启次数 |");
        report.AppendLine("|---|---|---|---|---|---|---|---|");
        var failures = new List<string>();
        var roundMetrics = new List<(Metrics HostBefore, Metrics HostAfter, long MaxEngineWs, int MaxEngineHandles, int EngineRestarts)>();
        var globalMaxHandles = 0;

        for (var round = 1; round <= 3; round++)
        {
            // 每轮开始前重置到当前引擎进程，统计本轮内因定期回收而发生的重启
            var currentInfo = await client.GetEngineInfoAsync();
            enginePid = currentInfo.ProcessId;
            var restarts = 0;
            var maxEngineWs = 0L;
            var maxEngineHandles = 0;

            var roundDir = Path.Combine(folder.FullPath, $"round{round}");
            Directory.CreateDirectory(roundDir);
            var files = new List<string>(500);
            for (var i = 0; i < 500; i++)
            {
                var file = Path.Combine(roundDir, $"doc_{i:000}.docx");
                File.Copy(source, file);
                files.Add(file);
            }

            var hostBefore = ReadMetrics(client.HostProcessId!.Value);
            void SampleEngine()
            {
                var engineMetrics = ReadMetrics(enginePid);
                if (engineMetrics.WorkingSet > maxEngineWs) maxEngineWs = engineMetrics.WorkingSet;
                if (engineMetrics.Handles > maxEngineHandles) maxEngineHandles = engineMetrics.Handles;
            }
            SampleEngine();
            var stopwatch = Stopwatch.StartNew();
            var succeeded = 0;
            var index = 0;

            foreach (var file in files)
            {
                var result = await client.ExecuteAsync(
                    "word.deep_replace",
                    typeof(ReplaceOptions),
                    new ReplaceOptions { FindText = "ALPHA_TOKEN", ReplaceText = "BETA_TOKEN" },
                    Context(file));
                if (result.IsSuccess) succeeded++;
                else failures.Add($"round{round} {Path.GetFileName(file)}: {result.Message}");

                index++;
                if (index % 100 == 0)
                {
                    // 查询引擎信息会顺带触发“定期回收”（每 200 次一个周期），这里采样并记录 PID 变化
                    var sampled = await client.GetEngineInfoAsync();
                    if (sampled.ProcessId != enginePid)
                    {
                        restarts++;
                        enginePid = sampled.ProcessId;
                    }
                    SampleEngine();
                }
            }
            stopwatch.Stop();
            var hostAfter = ReadMetrics(client.HostProcessId!.Value);
            SampleEngine();
            globalMaxHandles = Math.Max(globalMaxHandles, maxEngineHandles);
            roundMetrics.Add((hostBefore, hostAfter, maxEngineWs, maxEngineHandles, restarts));
            report.AppendLine($"| {round} | {stopwatch.Elapsed.TotalSeconds:F1}s | {succeeded}/500 | "
                + $"{hostBefore.WorkingSet / 1048576.0:F0} → {hostAfter.WorkingSet / 1048576.0:F0} | "
                + $"{hostBefore.Handles} → {hostAfter.Handles} | "
                + $"{maxEngineWs / 1048576.0:F0} | {maxEngineHandles} | {restarts} |");
            Directory.Delete(roundDir, recursive: true);
        }

        var reportPath = Environment.GetEnvironmentVariable("DBM_STABILITY_REPORT");
        if (!string.IsNullOrWhiteSpace(reportPath))
        {
            Directory.CreateDirectory(Path.GetDirectoryName(reportPath)!);
            File.WriteAllText(reportPath, report.ToString(), new UTF8Encoding(true));
        }

        Assert.Empty(failures.Take(10));
        Assert.Equal(1500, roundMetrics.Count * 500);

        // 句柄/内存不应持续暴涨：第 3 轮结束相对第 2 轮结束的增长给宽松上限
        var second = roundMetrics[1];
        var third = roundMetrics[2];
        Assert.True(third.HostAfter.WorkingSet - second.HostAfter.WorkingSet < 200L * 1024 * 1024,
            "宿主工作集持续上涨过多");
        Assert.True(third.HostAfter.Handles - second.HostAfter.Handles < 500,
            "宿主句柄持续上涨过多");
        // EngineHost 每 200 个请求主动重启引擎，引擎句柄/内存在一个上界内波动，不再随文档数线性增长
        Assert.True(globalMaxHandles < 7000, $"引擎句柄峰值过高：{globalMaxHandles}");
        Assert.True(roundMetrics.Max(r => r.MaxEngineWs) < 600L * 1024 * 1024, "引擎工作集峰值过高");

        var hostPid = client.HostProcessId!.Value;
        client.Dispose();
        await Task.Delay(1500);

        Assert.Throws<ArgumentException>(() => Process.GetProcessById(hostPid));
        var wordAfter = Process.GetProcessesByName("WINWORD").Select(p => p.Id).Where(id => !wordBefore.Contains(id)).ToList();
        Assert.Empty(wordAfter);
    }
}
