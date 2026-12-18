namespace DocBatchMaster.Core.Interfaces;

/// <summary>
/// 所有功能处理器的统一契约。调度器只认识这个接口；
/// 处理器请继承 <see cref="FileProcessorBase{TOptions}"/>，用强类型的参数，并在界面里为参数类型配一个 DataTemplate。
/// </summary>
public interface IFileProcessor
{
    /// <summary>唯一标识，例如 "word.deep_replace"。写进处理报告里。</summary>
    string Id { get; }

    string Name { get; }

    /// <summary>界面上按它分组，例如 "Word 处理"。</summary>
    string Category { get; }

    string Description { get; }

    /// <summary>能处理的扩展名，小写、带点，例如 ".docx"。不支持的扩展名，调度器会跳过这一步。</summary>
    IReadOnlySet<string> SupportedExtensions { get; }

    /// <summary>参数类型。界面按它找对应的 DataTemplate。</summary>
    Type OptionsType { get; }

    object CreateDefaultOptions();

    Task<ProcessResult> ExecuteAsync(object options, FileContext context, CancellationToken token);
}

/// <summary>
/// 可选：处理器（或代理）声明批处理时允许同时处理几个文件。
/// 文档引擎处理器是单线程 CPU 密集的 COM 自动化，多开独立引擎实例才能利用多核；
/// 调度器读取这个值决定并行度，处理器自己负责把并发调用路由到不同的引擎实例。
/// </summary>
public interface IFileParallelism
{
    int ParallelFileCount { get; }
}

/// <summary>处理器基类：参数是强类型，参数类型就是界面配置模板的键。</summary>
public abstract class FileProcessorBase<TOptions> : IFileProcessor
    where TOptions : class, new()
{
    public abstract string Id { get; }
    public abstract string Name { get; }
    public abstract string Category { get; }
    public abstract string Description { get; }
    public abstract IReadOnlySet<string> SupportedExtensions { get; }

    public Type OptionsType => typeof(TOptions);

    object IFileProcessor.CreateDefaultOptions() => new TOptions();

    Task<ProcessResult> IFileProcessor.ExecuteAsync(object options, FileContext context, CancellationToken token)
        => ExecuteAsync((TOptions)options, context, token);

    protected abstract Task<ProcessResult> ExecuteAsync(TOptions options, FileContext context, CancellationToken token);
}
