using System.Diagnostics;
using System.Runtime.InteropServices;
using DocBatchMaster.Core;
using DocBatchMaster.Engines.Com;
using DocBatchMaster.Engines.Processors.DocEngine;
using DocBatchMaster.Engines.Processors.Formatting;
using DocBatchMaster.Tests.Engines;

namespace DocBatchMaster.Tests.Stability;

/// <summary>量化各 COM 操作的单次往返成本，为“合并打开/保存”与减少逐段往返提供依据。</summary>
[Collection("Engine")]
public sealed class MicroBenchTests(EngineTestFixture engine)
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
    public async Task MeasureComRoundTripCosts()
    {
        if (Environment.GetEnvironmentVariable("DBM_RUN_MICRO") != "1") return;
        var root = FindRepoRoot();
        var source = Directory.EnumerateFiles(Path.Combine(root, "stress-output", "corpus", "news"), "*.docx").OrderBy(p => p).First();
        var work = Path.Combine(root, "stress-output", "micro-out");
        if (Directory.Exists(work)) Directory.Delete(work, true);
        Directory.CreateDirectory(work);
        var lines = new List<string>();
        void Log(string line) { lines.Add(line); Console.WriteLine(line); File.WriteAllLines(Path.Combine(work, "micro.txt"), lines); }

        // 1) 单独测 WordComHost 里一次完整打开→保存→关闭的固定成本
        var sw = Stopwatch.StartNew();
        for (var i = 0; i < 3; i++)
        {
            var copy = Path.Combine(work, $"open_{i}.docx");
            File.Copy(source, copy);
            var r = await engine.Watermark.ExecuteAsync(new WatermarkOptions { Text = "内部资料" }, Context(copy), CancellationToken.None);
            if (!r.IsSuccess && !r.IsSkipped) Log("watermark failed: " + r.Message);
        }
        Log($"open+process+save+close (watermark, 3 docs): total {sw.Elapsed.TotalSeconds:F2}s, per doc {sw.Elapsed.TotalSeconds / 3:F2}s");

        // 2) 直接在 COM 线程上测量各操作
        var before = Stopwatch.StartNew();
        var profile = await engine.Host.RunAsync((handle, ct) =>
        {
            var app = handle.App;
            var result = new List<string>();
            var docs = app.Documents;
            var path = Path.Combine(work, "profile.docx");
            File.Copy(source, path, true);
            var open = Stopwatch.StartNew();
            var doc = docs.Open(path, ConfirmConversions: false, ReadOnly: false, AddToRecentFiles: false, PasswordDocument: "dbm-no-prompt", NoEncodingDialog: true);
            open.Stop();
            result.Add($"open alone: {open.ElapsedMilliseconds} ms");
            try
            {
                var paragraphs = doc.Paragraphs;
                var count = paragraphs.Count;
                var sw1 = Stopwatch.StartNew();
                long rangeCalls = 0, textCalls = 0, fontCalls = 0, formatCalls = 0;
                for (var i = 1; i <= count; i++)
                {
                    var p = paragraphs[i]; rangeCalls++;
                    var r = p.Range; rangeCalls++;
                    var t = (string)r.Text; textCalls++;
                }
                sw1.Stop();
                result.Add($"per-paragraph read (paragraphs[{count}], .Range, .Text): {sw1.ElapsedMilliseconds} ms total, {sw1.Elapsed.TotalMilliseconds / count:F2} ms/para");

                // 逐段落读字体/段落格式（统一格式现在的做法）
                var sw2 = Stopwatch.StartNew();
                for (var i = 1; i <= count; i++)
                {
                    var r = paragraphs[i].Range;
                    var f = (Word.Font)r.Font;
                    var s = (string)f.NameFarEast; var sa = (string)f.NameAscii; var sz = (float)f.Size; fontCalls += 4;
                    var pf = (Word.ParagraphFormat)r.ParagraphFormat;
                    var unit = (float)pf.CharacterUnitFirstLineIndent; var rule = (int)pf.LineSpacingRule; var spacing = (float)pf.LineSpacing; formatCalls += 3;
                }
                sw2.Stop();
                result.Add($"per-paragraph font/format read ({count} paras): {sw2.ElapsedMilliseconds} ms, {sw2.Elapsed.TotalMilliseconds / count:F2} ms/para");

                // 一次性读整篇 Range 的文本（对照：合并读取）
                var sw3 = Stopwatch.StartNew();
                var whole = doc.Content;
                var wholeText = (string)whole.Text;
                sw3.Stop();
                result.Add($"whole document range text ({wholeText.Length} chars): {sw3.ElapsedMilliseconds} ms");

                // 逐段落清理检查：现在的清理对每个段落做 Fields/InlineShapes/ShapeRange/Information 等调用
                var sw4 = Stopwatch.StartNew();
                for (var i = 1; i <= count; i++)
                {
                    var r = paragraphs[i].Range;
                    var t = (string)r.Text;
                    _ = r.Information[Word.WdInformation.wdWithInTable];
                    var fields = (Word.Fields)r.Fields; var fc = fields.Count;
                    var inline = (Word.InlineShapes)r.InlineShapes; var ic = inline.Count;
                    var shapes = (Word.ShapeRange)r.ShapeRange; var sc = shapes.Count;
                    if (fc + ic + sc < 0) throw new InvalidOperationException();
                }
                sw4.Stop();
                result.Add($"per-paragraph safety probes (Information/Fields/InlineShapes/ShapeRange) x{count}: {sw4.ElapsedMilliseconds} ms, {sw4.Elapsed.TotalMilliseconds / count:F2} ms/para");

                // 保存耗时
                doc.Save();
                var swSave = Stopwatch.StartNew();
                doc.Save();
                swSave.Stop();
                result.Add($"save (second call, no changes): {swSave.ElapsedMilliseconds} ms");
            }
            finally
            {
                try { doc.Close(Word.WdSaveOptions.wdDoNotSaveChanges); } catch { }
            }
            return string.Join("\n", result);
        });
        Log($"direct COM profile (total {before.Elapsed.TotalSeconds:F1}s incl engine startup):\n{profile}");

        // 3) 同一调用里重复打开同一文档 5 次的平均耗时
        var reopen = new List<long>();
        for (var i = 0; i < 5; i++)
        {
            var copy = Path.Combine(work, $"reopen_{i}.docx");
            File.Copy(source, copy, true);
            var s = Stopwatch.StartNew();
            var result = await engine.Watermark.ExecuteAsync(new WatermarkOptions { Text = "内部资料" }, Context(copy), CancellationToken.None);
            s.Stop();
            reopen.Add(s.ElapsedMilliseconds);
        }
        Log($"repeated watermark docs: {string.Join(", ", reopen)} ms, avg {reopen.Average():F0} ms");
    }
}
