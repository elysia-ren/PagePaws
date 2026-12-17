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

        // 用 CreateNew 原子占名：并发批次在同一秒写报告时互不覆盖。
        for (var n = 1; ; n++)
        {
            var path = n == 1
                ? Path.Combine(reportDirectory, $"处理报告_{timestamp:yyyyMMdd_HHmmss}.csv")
                : Path.Combine(reportDirectory, $"处理报告_{timestamp:yyyyMMdd_HHmmss}_{n}.csv");
            try
            {
                using var stream = new FileStream(path, FileMode.CreateNew, FileAccess.Write, FileShare.None);
                stream.Write(Utf8WithBom.GetPreamble());
                stream.Write(Utf8WithBom.GetBytes(builder.ToString()));
                stream.Flush(flushToDisk: true);
                return path;
            }
            catch (IOException) when (File.Exists(path))
            {
                // 同秒已有报告，尝试下一个序号
            }
        }
    }

    public static string OutcomeLabel(FileOutcome outcome) => outcome switch
    {
        FileOutcome.Success => "完成",
        FileOutcome.Skipped => "跳过",
        FileOutcome.Failed => "失败",
        FileOutcome.Cancelled => "已取消",
        _ => outcome.ToString(),
    };

    private static string Field(string? value) => CsvText.Field(value);
}
