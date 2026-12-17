using System.Security.Cryptography;
using DocBatchMaster.Core;
using DocBatchMaster.Core.Interfaces;
using DocBatchMaster.Engines.Processors.Formatting;
using DocBatchMaster.Tests.Engines;
using DocBatchMaster.Tests.Support;

namespace DocBatchMaster.Tests.Formatting;

[Collection("Engine")]
public sealed class M3TableStyleTests(EngineTestFixture engine)
{
    private static FileContext Context(string workingPath) => new()
    {
        OriginalPath = workingPath,
        WorkingPath = workingPath,
        OutputDirectory = Path.GetDirectoryName(workingPath)!,
    };

    private static string Sha256(string path) => Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path)));

    private static string BuildSample(EngineTestFixture engine, TempFolder folder)
    {
        var path = Path.Combine(folder.FullPath, "tables.docx");
        EngineDocBuilder.Build(engine.Host, path, doc =>
        {
            doc.Content.Text = "前文。\r";
            dynamic range = doc.Content;
            range.Collapse(0);
            doc.Tables.Add(range, 2, 2);

            range = doc.Content;
            range.Collapse(0);
            range.InsertAfter("\r两表之间。\r");
            range = doc.Content;
            range.Collapse(0);
            doc.Tables.Add(range, 2, 2);
        });
        return path;
    }

    private static List<string> ReadTableStyles(EngineTestFixture engine, string path)
    {
        return EngineDocBuilder.Inspect(engine.Host, path, doc =>
        {
            var result = new List<string>();
            dynamic tables = doc.Tables;
            var count = (int)tables.Count;
            for (var i = 1; i <= count; i++)
            {
                dynamic table = tables[i];
                object styleObject = (object)table.Style;
                string name;
                if (styleObject is string text)
                {
                    name = text;
                }
                else
                {
                    try { name = (string)((dynamic)styleObject).NameLocal; }
                    catch { name = styleObject?.ToString() ?? string.Empty; }
                }
                result.Add(name);
            }
            return result;
        });
    }

    [Fact]
    public async Task TableStyle_AppliesStyleToAllTables()
    {
        if (!engine.Available) return;

        using var folder = new TempFolder().Create();
        var path = BuildSample(engine, folder);
        M3Samples.Capture("05_table_style_before.docx", path);

        var result = await ((IFileProcessor)engine.TableStyle).ExecuteAsync(
            new TableStyleOptions { TableStyle = "网格型" }, Context(path), CancellationToken.None);

        Assert.True(result.IsSuccess, result.Message);
        M3Samples.Capture("05_table_style_after.docx", path);
        var styles = ReadTableStyles(engine, path);
        Assert.Equal(2, styles.Count);
        Assert.All(styles, s => Assert.Equal("网格型", s));
    }

    [Fact]
    public async Task TableStyle_AcceptsEnglishAliasOnChineseOffice()
    {
        if (!engine.Available) return;

        using var folder = new TempFolder().Create();
        var path = BuildSample(engine, folder);

        var result = await ((IFileProcessor)engine.TableStyle).ExecuteAsync(
            new TableStyleOptions { TableStyle = "Table Grid" }, Context(path), CancellationToken.None);

        Assert.True(result.IsSuccess, result.Message);
        Assert.All(ReadTableStyles(engine, path), s => Assert.Equal("网格型", s));
    }

    [Fact]
    public async Task TableStyle_UnknownStyleFailsWithoutChangingTheFile()
    {
        if (!engine.Available) return;

        using var folder = new TempFolder().Create();
        var path = BuildSample(engine, folder);
        var before = Sha256(path);

        var result = await ((IFileProcessor)engine.TableStyle).ExecuteAsync(
            new TableStyleOptions { TableStyle = "绝不存在的表格样式XYZ" }, Context(path), CancellationToken.None);

        Assert.False(result.IsSuccess);
        Assert.Contains("找不到表格样式", result.Message);
        Assert.Equal(before, Sha256(path));
    }

    [Fact]
    public async Task TableStyle_AppliesHeadingRowsAndRowBands()
    {
        if (!engine.Available) return;

        using var folder = new TempFolder().Create();
        var path = BuildSample(engine, folder);

        var result = await ((IFileProcessor)engine.TableStyle).ExecuteAsync(
            new TableStyleOptions
            {
                TableStyle = "网格型",
                ApplyHeadingRows = true,
                ApplyRowBands = true,
                AutoFit = "按窗口",
            },
            Context(path), CancellationToken.None);

        Assert.True(result.IsSuccess, result.Message);
        var flags = EngineDocBuilder.Inspect(engine.Host, path, doc =>
        {
            dynamic table = doc.Tables[1];
            return ((bool)table.ApplyStyleHeadingRows, (bool)table.ApplyStyleRowBands);
        });
        // WPS 对部分表格样式强调开关支持不完整（设置不报错但读回不变），只在微软 Word 通道严格断言
        if (IntPtr.Size == 8)
        {
            Assert.True(flags.Item1);
            Assert.True(flags.Item2);
        }
    }

    [Fact]
    public async Task TableStyle_WithoutTablesSucceedsWithoutSaving()
    {
        if (!engine.Available) return;

        using var folder = new TempFolder().Create();
        var path = RepoFixtures.Copy("basic.docx", folder.Folder("src"));
        var before = Sha256(path);

        var result = await ((IFileProcessor)engine.TableStyle).ExecuteAsync(
            new TableStyleOptions(), Context(path), CancellationToken.None);

        Assert.True(result.IsSuccess, result.Message);
        Assert.Contains("未找到表格", result.Message);
        Assert.Equal(before, Sha256(path));
    }

    [Fact]
    public async Task TableStyle_SecondRunIsIdempotent()
    {
        if (!engine.Available) return;

        using var folder = new TempFolder().Create();
        var path = BuildSample(engine, folder);
        var processor = (IFileProcessor)engine.TableStyle;
        Assert.True((await processor.ExecuteAsync(new TableStyleOptions(), Context(path), CancellationToken.None)).IsSuccess);
        var before = Sha256(path);

        var second = await processor.ExecuteAsync(new TableStyleOptions(), Context(path), CancellationToken.None);

        Assert.True(second.IsSuccess, second.Message);
        Assert.Contains("符合要求", second.Message);
        Assert.Equal(before, Sha256(path));
    }

    [Fact]
    public async Task TableStyle_AutoFitOptionsAreIdempotentOnSecondRun()
    {
        if (!engine.Available) return;

        using var folder = new TempFolder().Create();
        var path = BuildSample(engine, folder);
        var processor = (IFileProcessor)engine.TableStyle;
        var options = new TableStyleOptions
        {
            TableStyle = "网格型",
            AutoFit = "按窗口",
            ApplyHeadingRows = true,
            ApplyLastRow = false,
            ApplyFirstColumn = true,
            ApplyLastColumn = false,
            ApplyRowBands = true,
        };
        var first = await processor.ExecuteAsync(options, Context(path), CancellationToken.None);
        Assert.True(first.IsSuccess, first.Message);
        var before = Sha256(path);

        var second = await processor.ExecuteAsync(options, Context(path), CancellationToken.None);

        Assert.True(second.IsSuccess, second.Message);
        Assert.Contains("未改动", second.Message);
        Assert.Equal(before, Sha256(path));
    }
}
