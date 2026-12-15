using System.Text;
using DocBatchMaster.Core.Pipeline;

namespace DocBatchMaster.Core.Reporting;

/// <summary>把一次批次的每个文件结果写成 CSV（UTF-8 带 BOM，Excel 直接打开不乱码），放在输出目录的 _报告 子目录。</summary>
public static class BatchReportWriter
{
    private static readonly Encoding Utf8WithBom = new UTF8Encoding(encoderShouldEmitUTF8Identifier: true);

    public static string Write(string outputRootDir, IReadOnlyList<FileBatchResult> results, DateTime timestamp)
    {
        var reportDirectory = Path.Combine(Path.GetFullPath(outputRootDir), "_报告");
        Directory.CreateDirectory(reportDirectory);

        var path = Path.Combine(reportDirectory, $"处理报告_{timestamp:yyyyMMdd_HHmmss}.csv");
        for (var n = 2; File.Exists(path); n++)
            path = Path.Combine(reportDirectory, $"处理报告_{timestamp:yyyyMMdd_HHmmss}_{n}.csv");

        var builder = new StringBuilder();
        builder.Append("序号,原文件,输出相对路径,状态,说明,最终文件\r\n");
        for (var i = 0; i < results.Count; i++)
        {
            var result = results[i];
            builder.Append(i + 1).Append(',')
                .Append(Field(result.Input.SourcePath)).Append(',')
                .Append(Field(result.Input.RelativePath)).Append(',')
                .Append(Field(OutcomeLabel(result.Outcome))).Append(',')
                .Append(Field(result.Message)).Append(',')
                .Append(Field(result.FinalPath))
                .Append("\r\n");
        }

        File.WriteAllText(path, builder.ToString(), Utf8WithBom);
        return path;
    }

    public static string OutcomeLabel(FileOutcome outcome) => outcome switch
    {
        FileOutcome.Success => "完成",
        FileOutcome.Skipped => "跳过",
        FileOutcome.Failed => "失败",
        FileOutcome.Cancelled => "已取消",
        _ => outcome.ToString(),
    };

    private static string Field(string? value)
    {
        value ??= string.Empty;
        if (value.IndexOfAny([',', '"', '\r', '\n']) < 0) return value;
        return "\"" + value.Replace("\"", "\"\"") + "\"";
    }
}
