using System.IO.Compression;
using DocBatchMaster.Core;
using DocBatchMaster.Core.Interfaces;
using DocBatchMaster.Engines.Processors.Formatting;
using DocBatchMaster.Tests.Engines;
using DocBatchMaster.Tests.Support;

namespace DocBatchMaster.Tests.Formatting;

[Collection("Engine")]
public sealed class M3WatermarkTests(EngineTestFixture engine)
{
    private sealed record ShapeInfo(string Name, int Type, int Wrap);

    private static FileContext Context(string workingPath) => new()
    {
        OriginalPath = workingPath,
        WorkingPath = workingPath,
        OutputDirectory = Path.GetDirectoryName(workingPath)!,
    };

    private static string ReadHeaderXml(string docx)
    {
        using var archive = ZipFile.OpenRead(docx);
        var parts = new List<string>();
        foreach (var entry in archive.Entries.Where(e => e.FullName.StartsWith("word/header", StringComparison.OrdinalIgnoreCase)))
        {
            using var reader = new StreamReader(entry.Open());
            parts.Add(reader.ReadToEnd());
        }
        return string.Concat(parts);
    }

    private static List<ShapeInfo> HeaderWatermarks(EngineTestFixture engine, string path, int headerKind = 1)
    {
        return EngineDocBuilder.Inspect(engine.Host, path, doc =>
        {
            var result = new List<ShapeInfo>();
            dynamic header = doc.Sections[1].Headers[headerKind];
            if (!Convert.ToBoolean(header.Exists)) return result;
            dynamic shapes = header.Shapes;
            var count = (int)shapes.Count;
            for (var i = 1; i <= count; i++)
            {
                dynamic shape = shapes[i];
                var name = (string)shape.Name;
                if (name == WordWatermarkProcessor.WatermarkShapeName)
                    result.Add(new ShapeInfo(name, (int)shape.Type, (int)shape.WrapFormat.Type));
            }
            return result;
        });
    }

    [Fact]
    public async Task Watermark_AddsTextWatermarkBehindTextAndDoesNotStackOnRepeat()
    {
        if (!engine.Available) return;

        using var folder = new TempFolder().Create();
        var path = RepoFixtures.Copy("basic.docx", folder.Folder("src"));
        var processor = (IFileProcessor)engine.Watermark;
        M3Samples.Capture("03_watermark_before.docx", path);

        var first = await processor.ExecuteAsync(new WatermarkOptions(), Context(path), CancellationToken.None);
        Assert.True(first.IsSuccess, first.Message);
        M3Samples.Capture("03_watermark_after.docx", path);

        var shapes = HeaderWatermarks(engine, path);
        var watermark = Assert.Single(shapes);
        Assert.Equal(5, watermark.Wrap);            // wdWrapBehind 衬于文字下方
        Assert.Contains("DBM_WATERMARK", ReadHeaderXml(path));
        Assert.Contains("内部资料", ReadHeaderXml(path));

        var second = await processor.ExecuteAsync(new WatermarkOptions(), Context(path), CancellationToken.None);
        Assert.True(second.IsSuccess, second.Message);
        Assert.Contains("替换了 1 个旧水印", second.Message);
        Assert.Single(HeaderWatermarks(engine, path));    // 仍然只有一层水印
    }

    [Fact]
    public async Task Watermark_CanDeleteExistingAndRejectsInvalidScope()
    {
        if (!engine.Available) return;

        using var folder = new TempFolder().Create();
        var path = RepoFixtures.Copy("basic.docx", folder.Folder("src"));
        var processor = (IFileProcessor)engine.Watermark;
        var add = await processor.ExecuteAsync(new WatermarkOptions(), Context(path), CancellationToken.None);
        Assert.True(add.IsSuccess, add.Message);
        Assert.NotEmpty(HeaderWatermarks(engine, path));

        var delete = await processor.ExecuteAsync(
            new WatermarkOptions { DeleteExisting = true, PageScope = "全部页" }, Context(path), CancellationToken.None);
        Assert.True(delete.IsSuccess, delete.Message);
        Assert.Empty(HeaderWatermarks(engine, path));

        var invalid = await processor.ExecuteAsync(
            new WatermarkOptions { PageScope = "随便写" }, Context(path), CancellationToken.None);
        Assert.False(invalid.IsSuccess);
        Assert.Contains("页面范围", invalid.Message);

        var firstPage = await processor.ExecuteAsync(
            new WatermarkOptions { PageScope = "仅首页" }, Context(path), CancellationToken.None);
        Assert.True(firstPage.IsSuccess, firstPage.Message);
        // wdHeaderFooterFirstPage = 2
        Assert.NotEmpty(HeaderWatermarks(engine, path, headerKind: 2));
    }

    [Fact]
    public async Task Watermark_SupportsImageWatermarkAndReplacesTextWatermark()
    {
        if (!engine.Available) return;

        using var folder = new TempFolder().Create();
        var path = RepoFixtures.Copy("basic.docx", folder.Folder("src"));
        var png = Path.Combine(folder.FullPath, "dot.png");
        File.WriteAllBytes(png, EngineDocBuilder.OnePixelPng());
        var processor = (IFileProcessor)engine.Watermark;

        var textResult = await processor.ExecuteAsync(new WatermarkOptions(), Context(path), CancellationToken.None);
        Assert.True(textResult.IsSuccess, textResult.Message);

        var imageResult = await processor.ExecuteAsync(
            new WatermarkOptions { Text = string.Empty, ImagePath = png }, Context(path), CancellationToken.None);
        Assert.True(imageResult.IsSuccess, imageResult.Message);

        var shapes = HeaderWatermarks(engine, path);
        var watermark = Assert.Single(shapes);
        Assert.Equal(5, watermark.Wrap);
        Assert.Equal(13, watermark.Type);           // msoPicture
        Assert.Contains("DBM_WATERMARK", ReadHeaderXml(path));
    }

    [Fact]
    public async Task Watermark_AppliesToEvenPagesWhenTheSectionHasOddEvenHeaders()
    {
        if (!engine.Available) return;

        using var folder = new TempFolder().Create();
        var path = RepoFixtures.Copy("evenodd.docx", folder.Folder("src"));

        var result = await ((IFileProcessor)engine.Watermark).ExecuteAsync(new WatermarkOptions(), Context(path), CancellationToken.None);

        Assert.True(result.IsSuccess, result.Message);
        Assert.Single(HeaderWatermarks(engine, path, 1));
        Assert.Single(HeaderWatermarks(engine, path, 3));    // wdHeaderFooterEvenPages
    }

    [Fact]
    public async Task Watermark_ValidatesInputs()
    {
        if (!engine.Available) return;

        using var folder = new TempFolder().Create();
        var path = RepoFixtures.Copy("basic.docx", folder.Folder("src"));
        var processor = (IFileProcessor)engine.Watermark;

        var empty = await processor.ExecuteAsync(new WatermarkOptions { Text = " " }, Context(path), CancellationToken.None);
        Assert.False(empty.IsSuccess);
        Assert.Contains("水印文字", empty.Message);

        var missingImage = await processor.ExecuteAsync(
            new WatermarkOptions { ImagePath = Path.Combine(folder.FullPath, "missing.png") }, Context(path), CancellationToken.None);
        Assert.False(missingImage.IsSuccess);
        Assert.Contains("不存在", missingImage.Message);
    }
}
