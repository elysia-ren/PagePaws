namespace DocBatchMaster.Core;

/// <summary>一个文件在一个批次里的最终状态。</summary>
public enum FileOutcome
{
    Success,
    Skipped,
    Failed,
    Cancelled,
}

/// <summary>单个处理器处理单个文件的结果。</summary>
public sealed record ProcessResult
{
    public bool IsSuccess { get; init; }

    /// <summary>处理器认定这个文件不归自己处理（例如格式不合适）：算成功，但不算完成。</summary>
    public bool IsSkipped { get; init; }

    public string Message { get; init; } = string.Empty;

    /// <summary>处理器生成了新文件时填写，后续步骤会转而处理这个文件。</summary>
    public string? OutputFilePath { get; init; }

    public static ProcessResult Ok(string message, string? output = null) => new() { IsSuccess = true, Message = message, OutputFilePath = output };

    public static ProcessResult Skip(string reason) => new() { IsSuccess = true, IsSkipped = true, Message = reason };

    public static ProcessResult Fail(string message) => new() { Message = message };
}
