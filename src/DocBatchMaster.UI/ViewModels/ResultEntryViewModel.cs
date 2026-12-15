using DocBatchMaster.Core;
using DocBatchMaster.Core.Pipeline;
using DocBatchMaster.Core.Reporting;

namespace DocBatchMaster.UI.ViewModels;

/// <summary>处理结果列表里的一行。</summary>
public sealed class ResultEntryViewModel(FileBatchResult result)
{
    public string SourcePath => result.Input.SourcePath;

    public string RelativePath => result.Input.RelativePath;

    public FileOutcome Outcome => result.Outcome;

    public string OutcomeLabel => BatchReportWriter.OutcomeLabel(result.Outcome);

    public string Message => result.Message;

    public string? FinalPath => result.FinalPath;
}
