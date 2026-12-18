using System.Collections.Concurrent;
using System.Text;
using System.Text.Json;
using DocBatchMaster.Core;
using DocBatchMaster.Core.Interfaces;
using DocBatchMaster.Engines.Com;
using DocBatchMaster.Engines.Hosting;

// 文档引擎宿主（M4b）：同一个 Program.cs 编出 x64 / x86 两个 exe。
// 协议：stdin / stdout 上的 UTF-8 JSON 行；stdout 只输出协议消息，日志写 stderr。
// 请求 op：execute（按处理器 Id 分发）、cancel（按 targetId 取消）、engine_info、shutdown。

var utf8 = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false);
var input = new StreamReader(Console.OpenStandardInput(), utf8);
var output = new StreamWriter(Console.OpenStandardOutput(), utf8) { AutoFlush = true, NewLine = "\n" };
var writeLock = new SemaphoreSlim(1, 1);

async Task WriteAsync(EngineHostResponse response)
{
    await writeLock.WaitAsync().ConfigureAwait(false);
    try
    {
        await output.WriteLineAsync(EngineHostJson.Serialize(response)).ConfigureAwait(false);
        await output.FlushAsync().ConfigureAwait(false);
    }
    catch (Exception)
    {
        // 标准输出已关闭：UI 已经退出
    }
    finally
    {
        writeLock.Release();
    }
}

using var wordHost = new WordComHost();
wordHost.Log = message => Console.Error.WriteLine(message);
// Word 连续自动化会累积句柄/内存；单实例最多处理 200 个请求后主动重启，对调用方透明
wordHost.RecycleAfterOperations = 200;

// 宿主被外部强杀时，由 Job Object 连带结束它启动的 Word/WPS 进程（这些进程是 DCOM 拉起的，不是宿主子进程）
using var processJob = new EngineProcessJob();
_ = processJob.AssignCurrentProcess();
var jobWatchCts = new CancellationTokenSource();
var jobWatcher = Task.Run(async () =>
{
    while (!jobWatchCts.IsCancellationRequested)
    {
        try { processJob.Assign(wordHost.OwnedProcessIds); }
        catch (Exception) { /* 进程可能已经退出 */ }
        try
        {
            await Task.Delay(100, jobWatchCts.Token).ConfigureAwait(false);
        }
        catch (OperationCanceledException)
        {
            break;
        }
    }
});

var processors = new Dictionary<string, (IFileProcessor Processor, Type OptionsType)>(StringComparer.OrdinalIgnoreCase);
var wordHostType = typeof(WordComHost);
foreach (var type in typeof(WordComHost).Assembly.GetTypes()
             .Where(t => t is { IsAbstract: false, IsInterface: false } && typeof(IFileProcessor).IsAssignableFrom(t)))
{
    var constructor = type.GetConstructor(new[] { wordHostType });
    if (constructor is null) continue;    // OpenXML 处理器不在宿主里跑
    try
    {
        var processor = (IFileProcessor)constructor.Invoke(new object[] { wordHost });
        processors[processor.Id] = (processor, processor.OptionsType);
    }
    catch (Exception ex)
    {
        Console.Error.WriteLine($"初始化处理器 {type.Name} 失败：{ex.Message}");
    }
}

var running = new ConcurrentDictionary<int, CancellationTokenSource>();
var tasks = new ConcurrentDictionary<int, Task>();
using var shutdownCts = new CancellationTokenSource();

var exit = false;
while (!exit)
{
    string? line;
    try
    {
        line = await input.ReadLineAsync().ConfigureAwait(false);
    }
    catch (IOException)
    {
        break;
    }
    if (line is null) break;
    if (string.IsNullOrWhiteSpace(line)) continue;

    EngineHostRequest? request;
    try
    {
        request = EngineHostJson.Deserialize<EngineHostRequest>(line);
    }
    catch (JsonException ex)
    {
        await WriteAsync(new EngineHostResponse { Id = 0, Type = "error", Ok = false, Error = $"协议解析失败：{ex.Message}" }).ConfigureAwait(false);
        continue;
    }
    if (request is null) continue;

    switch (request.Op)
    {
        case "execute":
        {
            if (string.IsNullOrWhiteSpace(request.Processor) || !processors.TryGetValue(request.Processor, out var entry))
            {
                await WriteAsync(new EngineHostResponse { Id = request.Id, Type = "error", Ok = false, Error = $"未知处理器：{request.Processor}" }).ConfigureAwait(false);
                break;
            }
            if (string.IsNullOrWhiteSpace(request.File))
            {
                await WriteAsync(new EngineHostResponse { Id = request.Id, Type = "error", Ok = false, Error = "execute 请求缺少 file" }).ConfigureAwait(false);
                break;
            }

            var cts = CancellationTokenSource.CreateLinkedTokenSource(shutdownCts.Token);
            var taskId = request.Id;
            running[taskId] = cts;
            var processor = entry.Processor;
            var optionsType = entry.OptionsType;
            var task = Task.Run(async () =>
            {
                try
                {
                    await WriteAsync(new EngineHostResponse { Id = taskId, Type = "progress", Ok = true, Phase = "started" }).ConfigureAwait(false);

                    object options;
                    if (request.Options is { ValueKind: not (JsonValueKind.Undefined or JsonValueKind.Null) } element)
                    {
                        options = element.Deserialize(optionsType, EngineHostJson.Options)
                                  ?? throw new InvalidOperationException("无法解析处理器参数");
                    }
                    else
                    {
                        options = processor.CreateDefaultOptions();
                    }

                    var file = Path.GetFullPath(request.File);
                    var context = new FileContext
                    {
                        OriginalPath = string.IsNullOrWhiteSpace(request.OriginalPath) ? file : request.OriginalPath,
                        WorkingPath = file,
                        OutputDirectory = string.IsNullOrWhiteSpace(request.OutputDirectory)
                            ? Path.GetDirectoryName(file)!
                            : request.OutputDirectory,
                    };

                    var result = await processor.ExecuteAsync(options, context, cts.Token).ConfigureAwait(false);
                    await WriteAsync(new EngineHostResponse
                    {
                        Id = taskId,
                        Type = "result",
                        Ok = result.IsSuccess,
                        Skipped = result.IsSkipped,
                        Message = result.Message,
                        OutputFilePath = result.OutputFilePath,
                    }).ConfigureAwait(false);
                }
                catch (OperationCanceledException)
                {
                    await WriteAsync(new EngineHostResponse { Id = taskId, Type = "cancelled", Ok = false, Error = "已取消" }).ConfigureAwait(false);
                }
                catch (Exception ex)
                {
                    await WriteAsync(new EngineHostResponse { Id = taskId, Type = "error", Ok = false, Error = ex.Message }).ConfigureAwait(false);
                }
                finally
                {
                    running.TryRemove(taskId, out _);
                    cts.Dispose();
                }
            });
            tasks[taskId] = task;
            _ = task.ContinueWith(t => { tasks.TryRemove(taskId, out var ignored); }, TaskScheduler.Default);
            break;
        }
        case "cancel":
        {
            if (request.TargetId is int target && running.TryGetValue(target, out var targetCts))
            {
                try { targetCts.Cancel(); }
                catch (ObjectDisposedException) { /* 刚好结束 */ }
                await WriteAsync(new EngineHostResponse { Id = request.Id, Type = "cancel_ack", Ok = true, Message = "已发送取消" }).ConfigureAwait(false);
            }
            else
            {
                await WriteAsync(new EngineHostResponse { Id = request.Id, Type = "cancel_ack", Ok = true, Message = "目标任务不存在或已结束" }).ConfigureAwait(false);
            }
            break;
        }
        case "engine_status":
        {
            // 被动查询：只读当前状态，不启动引擎、不排队。
            var info = wordHost.TryGetEngineInfo();
            await WriteAsync(new EngineHostResponse
            {
                Id = request.Id,
                Type = info is null ? "engine_idle" : "engine_info",
                Ok = true,
                Product = info?.Product,
                Version = info?.Version,
                ProcessId = info?.ProcessId ?? 0,
                // 引擎可能由多个受管进程组成（WPS 常见）：全部返回，残留检测才能覆盖完整。
                ProcessIds = wordHost.OwnedProcessIds.ToArray(),
                Generation = wordHost.RunningEngineGeneration,
            }).ConfigureAwait(false);
            break;
        }
        case "engine_info":
        {
            var infoTask = Task.Run(async () =>
            {
                try
                {
                    var info = await wordHost.GetEngineInfoAsync(shutdownCts.Token).ConfigureAwait(false);
                    processJob.Assign(wordHost.OwnedProcessIds);
                    await WriteAsync(new EngineHostResponse
                    {
                        Id = request.Id,
                        Type = "engine_info",
                        Ok = true,
                        Product = info.Product,
                        Version = info.Version,
                        ProcessId = info.ProcessId,
                    }).ConfigureAwait(false);
                }
                catch (OperationCanceledException)
                {
                    await WriteAsync(new EngineHostResponse { Id = request.Id, Type = "cancelled", Ok = false, Error = "已取消" }).ConfigureAwait(false);
                }
                catch (Exception ex)
                {
                    await WriteAsync(new EngineHostResponse { Id = request.Id, Type = "error", Ok = false, Error = ex.Message }).ConfigureAwait(false);
                }
            });
            tasks[request.Id] = infoTask;
            _ = infoTask.ContinueWith(_ => { tasks.TryRemove(request.Id, out var ignored); }, TaskScheduler.Default);
            break;
        }
        case "shutdown":
        {
            await WriteAsync(new EngineHostResponse { Id = request.Id, Type = "shutdown_ack", Ok = true }).ConfigureAwait(false);
            exit = true;
            break;
        }
        default:
            await WriteAsync(new EngineHostResponse { Id = request.Id, Type = "error", Ok = false, Error = $"未知操作：{request.Op}" }).ConfigureAwait(false);
            break;
    }
}

shutdownCts.Cancel();
var allTasks = tasks.Values.ToArray();
if (allTasks.Length > 0)
{
    await Task.WhenAny(Task.WhenAll(allTasks), Task.Delay(TimeSpan.FromSeconds(10))).ConfigureAwait(false);
}
wordHost.Dispose();
jobWatchCts.Cancel();
try { await jobWatcher.ConfigureAwait(false); }
catch (Exception) { /* 观察任务已停止 */ }
processJob.Dispose();
try { await output.FlushAsync().ConfigureAwait(false); }
catch (Exception) { /* 管道已关闭 */ }
return 0;
