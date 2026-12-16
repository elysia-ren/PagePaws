using DocBatchMaster.Core;
using DocBatchMaster.Core.Interfaces;
using DocBatchMaster.Engines.Processors.Formatting;
using DocBatchMaster.Tests.Engines;
using DocBatchMaster.Tests.Support;

namespace DocBatchMaster.Tests.Formatting;

[Collection("Engine")]
public sealed class M3ImageWidthTests(EngineTestFixture engine)
{
    private sealed record InlineImageInfo(float Width, float Height, int LockAspectRatio);

    private static FileContext Context(string workingPath) => new()
    {
        OriginalPath = workingPath,
        WorkingPath = workingPath,
        OutputDirectory = Path.GetDirectoryName(workingPath)!,
    };

    private static List<InlineImageInfo> ReadImages(EngineTestFixture engine, string path)
        => EngineDocBuilder.Inspect(engine.Host, path, doc =>
        {
            var result = new List<InlineImageInfo>();
            dynamic shapes = doc.InlineShapes;
            var count = (int)shapes.Count;
            for (var i = 1; i <= count; i++)
            {
                dynamic shape = shapes[i];
                result.Add(new InlineImageInfo(
                    Convert.ToSingle(shape.Width),
                    Convert.ToSingle(shape.Height),
                    Convert.ToInt32(shape.LockAspectRatio)));
            }
            return result;
        });

    private static string BuildSample(EngineTestFixture engine, TempFolder folder)
    {
        var path = Path.Combine(folder.FullPath, "images.docx");
        var png = Path.Combine(folder.FullPath, "dot.png");
        File.WriteAllBytes(png, EngineDocBuilder.OnePixelPng());

        EngineDocBuilder.Build(engine.Host, path, doc =>
        {
            doc.Content.Text = "图片一：";
            dynamic range = doc.Content;
            range.Collapse(0);
            dynamic picture = doc.InlineShapes.AddPicture(png, false, true, range);
            picture.LockAspectRatio = 0;
            picture.Width = 300f;
            picture.Height = 150f;

            range = doc.Content;
            range.Collapse(0);
            range.InsertAfter("\r图片二：");
            range = doc.Content;
            range.Collapse(0);
            dynamic small = doc.InlineShapes.AddPicture(png, false, true, range);
            small.LockAspectRatio = 0;
            small.Width = 50f;
            small.Height = 25f;
        });
        return path;
    }

    [Fact]
    public async Task ImageWidth_ResizesLargeImagesLocksAspectRatioAndLeavesSmallImagesAloneByDefault()
    {
        if (!engine.Available) return;

        using var folder = new TempFolder().Create();
        var path = BuildSample(engine, folder);
        var processor = (IFileProcessor)engine.ImageWidth;
        M3Samples.Capture("04_image_width_before.docx", path);

        var result = await processor.ExecuteAsync(new ImageWidthOptions { WidthCm = 10 }, Context(path), CancellationToken.None);

        Assert.True(result.IsSuccess, result.Message);
        M3Samples.Capture("04_image_width_after.docx", path);
        Assert.Contains("1 张小图未放大", result.Message);

        var images = ReadImages(engine, path);
        Assert.Equal(2, images.Count);
        var big = images[0];
        // WPS 会把形状尺寸对齐到它自己的最小刻度（实测 282.75pt vs 目标 283.46pt），给 1.5pt 容差
        var expectedWidth = 10 * 72f / 2.54f;
        Assert.InRange(big.Width, expectedWidth - 1.5f, expectedWidth + 1.5f);
        Assert.InRange(big.Height, big.Width / 2f - 1.5f, big.Width / 2f + 1.5f);    // 原来 300×150，仍为 2:1
        Assert.Equal(-1, big.LockAspectRatio);                 // msoTrue

        var small = images[1];
        Assert.InRange(small.Width, 48.5f, 51.5f);           // WPS 会对齐到自己的刻度（实测 49.5pt）
        Assert.InRange(small.Height, 23.5f, 26.5f);
        Assert.Equal(-1, small.LockAspectRatio);
    }

    [Fact]
    public async Task ImageWidth_EnlargesSmallImagesWhenTheSwitchIsTurnedOff()
    {
        if (!engine.Available) return;

        using var folder = new TempFolder().Create();
        var path = BuildSample(engine, folder);
        var processor = (IFileProcessor)engine.ImageWidth;

        var result = await processor.ExecuteAsync(
            new ImageWidthOptions { WidthCm = 10, DontEnlargeSmallImages = false }, Context(path), CancellationToken.None);

        Assert.True(result.IsSuccess, result.Message);
        var images = ReadImages(engine, path);
        var expectedWidth = 10 * 72f / 2.54f;
        Assert.All(images, image => Assert.InRange(image.Width, expectedWidth - 1.5f, expectedWidth + 1.5f));
        Assert.All(images, image => Assert.InRange(image.Height, image.Width / 2f - 1.5f, image.Width / 2f + 1.5f));
    }

    [Fact]
    public async Task ImageWidth_SecondRunDoesNotRewriteTheFile()
    {
        if (!engine.Available) return;

        using var folder = new TempFolder().Create();
        var path = BuildSample(engine, folder);
        var processor = (IFileProcessor)engine.ImageWidth;
        var first = await processor.ExecuteAsync(new ImageWidthOptions { WidthCm = 10 }, Context(path), CancellationToken.None);
        Assert.True(first.IsSuccess, first.Message);
        var bytes = await File.ReadAllBytesAsync(path);

        var second = await processor.ExecuteAsync(new ImageWidthOptions { WidthCm = 10 }, Context(path), CancellationToken.None);

        Assert.True(second.IsSuccess, second.Message);
        Assert.Equal(bytes, await File.ReadAllBytesAsync(path));
    }

    [Fact]
    public async Task ImageWidth_ReportsAspectRatioOnlyChangeInsteadOfUnchanged()
    {
        if (!engine.Available) return;

        using var folder = new TempFolder().Create();
        var path = Path.Combine(folder.FullPath, "small-images.docx");
        var png = Path.Combine(folder.FullPath, "dot.png");
        File.WriteAllBytes(png, EngineDocBuilder.OnePixelPng());
        EngineDocBuilder.Build(engine.Host, path, doc =>
        {
            doc.Content.Text = "小图一：";
            for (var i = 0; i < 2; i++)
            {
                dynamic range = doc.Content;
                range.Collapse(0);
                dynamic picture = doc.InlineShapes.AddPicture(png, false, true, range);
                picture.LockAspectRatio = 0;
                picture.Width = 40f;
                picture.Height = 20f;
                if (i == 0) range.InsertAfter("\r小图二：");
            }
        });

        var result = await ((IFileProcessor)engine.ImageWidth).ExecuteAsync(
            new ImageWidthOptions { WidthCm = 10 }, Context(path), CancellationToken.None);

        Assert.True(result.IsSuccess, result.Message);
        Assert.Contains("锁定 2 张图片", result.Message);
        Assert.DoesNotContain("文件未改动", result.Message);
        Assert.All(ReadImages(engine, path), image => Assert.Equal(-1, image.LockAspectRatio));
    }

    [Fact]
    public async Task ImageWidth_RejectsNonPositiveWidth()
    {
        if (!engine.Available) return;

        using var folder = new TempFolder().Create();
        var path = BuildSample(engine, folder);

        var result = await ((IFileProcessor)engine.ImageWidth).ExecuteAsync(
            new ImageWidthOptions { WidthCm = 0 }, Context(path), CancellationToken.None);

        Assert.False(result.IsSuccess);
        Assert.Contains("必须大于 0", result.Message);
    }

    [Fact]
    public async Task ImageWidth_RespectsIgnoreThresholdAndFloatingSwitch()
    {
        if (!engine.Available) return;

        using var folder = new TempFolder().Create();
        var path = BuildSample(engine, folder);

        var result = await ((IFileProcessor)engine.ImageWidth).ExecuteAsync(
            new ImageWidthOptions { WidthCm = 10, IgnoreSmallerThanPoints = 100, IncludeFloatingImages = false },
            Context(path), CancellationToken.None);

        Assert.True(result.IsSuccess, result.Message);
        var images = ReadImages(engine, path);
        var expectedWidth = 10 * 72f / 2.54f;
        // BuildSample：300pt 大图 → 调整到 10cm；50pt 小图小于 100pt 阈值 → 被忽略不处理
        Assert.InRange(images[0].Width, expectedWidth - 1.5f, expectedWidth + 1.5f);
        Assert.InRange(images[1].Width, 48.5f, 51.5f);
    }
}
