using DocBatchMaster.Core;
using DocBatchMaster.Core.Interfaces;

namespace DocBatchMaster.Engines.Hosting;

/// <summary>
/// UI 进程里的文档引擎处理器代理：元数据/参数类型沿用原处理器（界面表单不用改），
/// ExecuteAsync 通过 EngineHostRouter 发到对应位数的 EngineHost 进程执行。
/// </summary>
public sealed class RemoteEngineProcessor(IFileProcessor metadata, EngineHostRouter router) : IFileProcessor, IFileParallelism
{
    /// <summary>文档引擎调用可以由多个引擎实例并行；并发度由路由器按其通道数决定。</summary>
    public int ParallelFileCount => router.ParallelFileCount;

    public string Id => metadata.Id;

    public string Name => metadata.Name;

    public string Category => metadata.Category;

    public string Description => metadata.Description;

    public IReadOnlySet<string> SupportedExtensions => metadata.SupportedExtensions;

    public Type OptionsType => metadata.OptionsType;

    public object CreateDefaultOptions() => metadata.CreateDefaultOptions();

    public Task<ProcessResult> ExecuteAsync(object options, FileContext context, CancellationToken token)
        => router.ExecuteAsync(Id, OptionsType, options, context, token);
}
