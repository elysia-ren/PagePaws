namespace DocBatchMaster.Core;

/// <summary>一个文件在流水线里流转的上下文。处理器只能改 WorkingPath 指向的文件，它永远是副本。</summary>
public sealed class FileContext
{
    /// <summary>用户的原文件。只读，任何处理器都不得修改它。</summary>
    public required string OriginalPath { get; init; }

    /// <summary>当前工作文件所在的目录。</summary>
    public required string OutputDirectory { get; init; }

    /// <summary>当前正在处理的文件。上一步生成了新文件时，调度器会把它换成新文件。</summary>
    public required string WorkingPath { get; set; }

    /// <summary>步骤之间传递数据用，例如"替换了几处"。</summary>
    public Dictionary<string, object> SharedData { get; } = new();
}

/// <summary>批次里的一个输入文件。<paramref name="RelativePath"/> 是它在输出目录里对应的相对路径，批次内唯一。</summary>
public sealed record BatchInput(string SourcePath, string RelativePath);
