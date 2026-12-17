using System.Text;
using DocBatchMaster.Core;
using DocBatchMaster.Core.Pipeline;
using DocBatchMaster.Core.Reporting;
using DocBatchMaster.Tests.Support;

namespace DocBatchMaster.Tests.Core;

public sealed class BatchReportWriterTests
{
    private static FileBatchResult Result(string source, string relative, FileOutcome outcome, string message, string? final = null)
        => new(new BatchInput(source, relative), outcome, message, final);

    [Fact]
    public void WritesUtf8BomCsvIntoReportSubfolder()
    {
        using var folder = new TempFolder().Create();
        var results = new[]
        {
            Result(@"C:\输入\a.docx", "a.docx", FileOutcome.Success, "完成 1 步", @"C:\输出\a.docx"),
            Result(@"C:\输入\b.docx", "b.docx", FileOutcome.Failed, "「全文档深度查找替换」失败：文档受密码保护"),
        };

        var path = BatchReportWriter.Write(folder.FullPath, results, new DateTime(2026, 12, 15, 10, 20, 30));

        Assert.Equal(Path.Combine(folder.FullPath, "_报告"), Path.GetDirectoryName(path));
        Assert.Equal("处理报告_20261215_102030.csv", Path.GetFileName(path));

        var bytes = File.ReadAllBytes(path);
        Assert.True(bytes.Length > 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF);

        var text = Encoding.UTF8.GetString(bytes, 3, bytes.Length - 3);
        var lines = text.Split("\r\n", StringSplitOptions.RemoveEmptyEntries);
        Assert.Equal("序号,原文件,输出相对路径,状态,说明,最终文件", lines[0]);
        Assert.Equal(3, lines.Length);
        Assert.Contains("完成,完成 1 步", lines[1]);
        Assert.Contains("失败", lines[2]);
    }

    [Fact]
    public void EscapesCommasQuotesAndNewlines()
    {
        using var folder = new TempFolder().Create();
        var results = new[]
        {
            Result("a,b.docx", "a,b.docx", FileOutcome.Failed, "第一行\n第二行 \"引号\""),
        };

        var path = BatchReportWriter.Write(folder.FullPath, results, new DateTime(2026, 1, 2, 3, 4, 5));
        var text = File.ReadAllText(path, Encoding.UTF8);

        Assert.Contains("\"a,b.docx\",\"a,b.docx\"", text);
        Assert.Contains("\"第一行\n第二行 \"\"引号\"\"\"", text);
    }

    [Fact]
    public void DoesNotOverwriteAReportWhenCalledTwiceInTheSameSecond()
    {
        using var folder = new TempFolder().Create();
        var results = Array.Empty<FileBatchResult>();
        var timestamp = new DateTime(2026, 12, 15, 10, 20, 30);

        var first = BatchReportWriter.Write(folder.FullPath, results, timestamp);
        var second = BatchReportWriter.Write(folder.FullPath, results, timestamp);

        Assert.NotEqual(first, second);
        Assert.True(File.Exists(first));
        Assert.True(File.Exists(second));
    }

    [Fact]
    public void ConcurrentWritesInTheSameSecondCreateDistinctCompleteReports()
    {
        using var folder = new TempFolder().Create();
        var timestamp = new DateTime(2026, 12, 15, 10, 20, 30);
        var results = Enumerable.Range(0, 8)
            .Select(i => Result($"source-{i}.docx", $"out-{i}.docx", FileOutcome.Success, $"完成 {i} 步"))
            .ToArray();

        var paths = new System.Collections.Concurrent.ConcurrentBag<string>();
        Parallel.For(0, 16, _ => paths.Add(BatchReportWriter.Write(folder.FullPath, results, timestamp)));

        Assert.Equal(16, paths.Distinct(StringComparer.OrdinalIgnoreCase).Count());
        foreach (var path in paths)
        {
            var text = File.ReadAllText(path, Encoding.UTF8);
            Assert.Contains("source-7.docx", text);
            Assert.Equal(9, text.Split("\r\n", StringSplitOptions.RemoveEmptyEntries).Length);    // 表头 + 8 行
        }
    }

    [Fact]
    public void NeutralizesSpreadsheetFormulaInjectionInTextFields()
    {
        using var folder = new TempFolder().Create();
        var results = new[]
        {
            Result("=HYPERLINK(\"https://example.com\",\"打开文件\").docx", "+cmd.docx", FileOutcome.Failed, "@SUM(1+1)"),
            Result("normal.docx", "-1+1.docx", FileOutcome.Failed, "  =SUM(1+1)"),
        };

        var path = BatchReportWriter.Write(folder.FullPath, results, new DateTime(2026, 12, 15, 10, 20, 30));
        var text = File.ReadAllText(path, Encoding.UTF8);

        Assert.Contains("\"'=HYPERLINK", text);
        Assert.Contains("'+cmd.docx", text);
        Assert.Contains("'@SUM(1+1)", text);
        Assert.Contains("'-1+1.docx", text);
        Assert.Contains("'  =SUM(1+1)", text);
    }
}
