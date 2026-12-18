using System.Text;
using DocBatchMaster.Core;
using DocBatchMaster.Core.Interfaces;
using DocBatchMaster.Engines.Processors.DocEngine;
using DocBatchMaster.Tests.Engines;

namespace DocBatchMaster.Tests.Stability;

/// <summary>一次性诊断：把压测中失败的文件逐个重跑“转 PDF”，记录真实错误（HRESULT）。</summary>
[Collection("Engine")]
public sealed class RerunFailedFilesTests(EngineTestFixture engine)
{
    private static string FindRepoRoot()
    {
        var directory = new DirectoryInfo(AppContext.BaseDirectory);
        while (directory is not null)
        {
            if (Directory.Exists(Path.Combine(directory.FullName, "tests", "fixtures"))) return directory.FullName;
            directory = directory.Parent;
        }
        throw new DirectoryNotFoundException("找不到仓库根目录");
    }

    private static FileContext Context(string path) => new()
    {
        OriginalPath = path,
        WorkingPath = path,
        OutputDirectory = Path.GetDirectoryName(path)!,
    };

    [Fact]
    public async Task RerunEveryFailedFileThroughToPdfAndRecordTheError()
    {
        if (Environment.GetEnvironmentVariable("DBM_RUN_RERUN_FAILED") != "1") return;
        if (!engine.Available) return;

        var root = FindRepoRoot();
        var listPath = Path.Combine(root, "stress-output", "failed-files.txt");
        var reportPath = Path.Combine(root, "stress-output", "rerun-failed-report.txt");
        var files = File.ReadAllLines(listPath).Where(File.Exists).ToList();
        var report = new StringBuilder();
        report.AppendLine($"重跑 {files.Count} 个失败文件：只执行“转 PDF”，文件为失败时保留下来的中间产物。");
        var ok = 0;
        var fail = 0;
        foreach (var file in files)
        {
            var work = Path.Combine(Path.GetTempPath(), "dbm-rerun", Guid.NewGuid().ToString("N"), Path.GetFileName(file));
            Directory.CreateDirectory(Path.GetDirectoryName(work)!);
            File.Copy(file, work, overwrite: true);
            var result = await ((IFileProcessor)engine.ToPdf).ExecuteAsync(new ToPdfOptions(), Context(work), CancellationToken.None);
            if (result.IsSuccess) ok++;
            else fail++;
            var line = $"{Path.GetFileName(file)}: success={result.IsSuccess} skipped={result.IsSkipped} message={result.Message}";
            report.AppendLine(line);
            Console.WriteLine(line);
            try { Directory.Delete(Path.GetDirectoryName(work)!, recursive: true); } catch { }
        }
        report.AppendLine($"合计：成功 {ok}，失败 {fail}。");
        File.WriteAllText(reportPath, report.ToString(), new UTF8Encoding(true));
        Assert.Equal(0, fail);
    }
}
