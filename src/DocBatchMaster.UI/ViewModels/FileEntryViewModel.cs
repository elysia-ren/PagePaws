using DocBatchMaster.Core;

namespace DocBatchMaster.UI.ViewModels;

/// <summary>文件列表里的一行。</summary>
public sealed class FileEntryViewModel(BatchInput input)
{
    public string SourcePath => input.SourcePath;

    /// <summary>在输出目录里对应的相对路径（界面上展示这个）。</summary>
    public string RelativePath => input.RelativePath;

    public override string ToString() => RelativePath;
}
