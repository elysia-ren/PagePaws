using System.Security.Cryptography;
using DocBatchMaster.Core;
using DocBatchMaster.Core.Pipeline;
using DocBatchMaster.Engines.Processors.Formatting;
using DocBatchMaster.Tests.Engines;
using DocBatchMaster.Tests.Support;

namespace DocBatchMaster.Tests.Formatting;

[Collection("Engine")]
public sealed class M3ChainTests(EngineTestFixture engine)
{
    private sealed record ParagraphSnapshot(string Text, string FarEast, double Size, double UnitIndent, int SpacingRule);

    private sealed record ChainSnapshot(
        List<ParagraphSnapshot> Paragraphs,
        string TableStyle,
        int WatermarkCount,
        int WatermarkWrap,
        float ImageWidth,
        float ImageHeight,
        int ImageLock);

    private static string Sha256(string path) => Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path)));

    private static ChainSnapshot ReadSnapshot(EngineTestFixture engine, string path)
    {
        return EngineDocBuilder.Inspect(engine.Host, path, doc =>
        {
            var paragraphs = new List<ParagraphSnapshot>();
            var count = (int)doc.Paragraphs.Count;
            for (var i = 1; i <= count; i++)
            {
                dynamic paragraph = doc.Paragraphs[i];
                dynamic range = paragraph.Range;
                dynamic font = range.Font;
                dynamic format = range.ParagraphFormat;
                paragraphs.Add(new ParagraphSnapshot(
                    ((string)range.Text).TrimEnd('\r'),    // 单元格末尾的 \a 保留，避免把表格单元格段落误判为空段落
                    (string)font.NameFarEast,
                    Convert.ToDouble(font.Size),
                    Convert.ToDouble(format.CharacterUnitFirstLineIndent),
                    Convert.ToInt32(format.LineSpacingRule)));
            }

            string tableStyle = string.Empty;
            dynamic tables = doc.Tables;
            if ((int)tables.Count > 0)
            {
                dynamic table = tables[1];
                object styleObject = (object)table.Style;
                if (styleObject is string text)
                {
                    tableStyle = text;
                }
                else
                {
                    try { tableStyle = (string)((dynamic)styleObject).NameLocal; }
                    catch { tableStyle = styleObject?.ToString() ?? string.Empty; }
                }
            }

            var watermarkCount = 0;
            var watermarkWrap = -1;
            try
            {
                dynamic header = doc.Sections[1].Headers[1];
                if (Convert.ToBoolean(header.Exists))
                {
                    dynamic shapes = header.Shapes;
                    var shapeCount = (int)shapes.Count;
                    for (var i = 1; i <= shapeCount; i++)
                    {
                        dynamic shape = shapes[i];
                        if ((string)shape.Name == WordWatermarkProcessor.WatermarkShapeName)
                        {
                            watermarkCount++;
                            watermarkWrap = (int)shape.WrapFormat.Type;
                        }
                    }
                }
            }
            catch { /* 没有页眉就保持 0 */ }

            float imageWidth = 0, imageHeight = 0;
            var imageLock = 0;
            dynamic inlineShapes = doc.InlineShapes;
            if ((int)inlineShapes.Count > 0)
            {
                dynamic image = inlineShapes[1];
                imageWidth = Convert.ToSingle(image.Width);
                imageHeight = Convert.ToSingle(image.Height);
                imageLock = Convert.ToInt32(image.LockAspectRatio);
            }

            return new ChainSnapshot(paragraphs, tableStyle, watermarkCount, watermarkWrap, imageWidth, imageHeight, imageLock);
        });
    }

    private static string BuildCompositeDocument(EngineTestFixture engine, string directory)
    {
        Directory.CreateDirectory(directory);
        var path = Path.Combine(directory, "chain.docx");
        var png = Path.Combine(directory, "dot.png");
        File.WriteAllBytes(png, EngineDocBuilder.OnePixelPng());

        EngineDocBuilder.Build(engine.Host, path, doc =>
        {
            doc.Content.Text = "排版测试标题\r\r正文第一段  多  空格  \r\r正文第二段。\r";
            dynamic heading = doc.Paragraphs[1];
            heading.Style = -2;                  // wdStyleHeading1
            heading.Range.Font.NameFarEast = "黑体";
            heading.Range.Font.Size = 16;

            dynamic range = doc.Content;
            range.Collapse(0);
            range.InsertAfter("图片段落：");
            range = doc.Content;
            range.Collapse(0);
            dynamic picture = doc.InlineShapes.AddPicture(png, false, true, range);
            picture.LockAspectRatio = 0;
            picture.Width = 300f;
            picture.Height = 150f;

            range = doc.Content;
            range.Collapse(0);
            range.InsertAfter("\r附注段落。");
            range = doc.Content;
            range.Collapse(0);
            doc.Tables.Add(range, 2, 2);
        });
        return path;
    }

    [Fact]
    public async Task AllFiveFormattingStepsRunInSequenceAndProduceTheExpectedDocument()
    {
        if (!engine.Available) return;

        using var folder = new TempFolder().Create();
        var sourceDir = folder.Folder("输入");
        var outputDir = folder.Folder("输出");
        var sourceInInput = BuildCompositeDocument(engine, sourceDir);
        var originalHash = Sha256(sourceInInput);
        M3Samples.Capture("06_chain_before.docx", sourceInInput);

        PipelineStep[] steps =
        [
            new(engine.Cleanup, new CleanupOptions()),
            new(engine.UnifyFormat, new UnifyFormatOptions()),
            new(engine.Watermark, new WatermarkOptions()),
            new(engine.ImageWidth, new ImageWidthOptions { WidthCm = 10 }),
            new(engine.TableStyle, new TableStyleOptions()),
        ];
        var inputs = new[] { new BatchInput(sourceInInput, "chain.docx") };
        var summary = await new BatchPipelineExecutor().ExecuteBatchAsync(inputs, steps, outputDir, null, CancellationToken.None);

        var result = Assert.Single(summary.Results);
        Assert.Equal(FileOutcome.Success, result.Outcome);
        Assert.NotNull(result.FinalPath);
        Assert.Equal(originalHash, Sha256(sourceInInput));    // 原文件不变

        var snapshot = ReadSnapshot(engine, result.FinalPath!);
        M3Samples.Capture("06_chain_after.docx", result.FinalPath!);

        Assert.Contains(snapshot.Paragraphs, p => p.Text == "正文第一段 多 空格");
        Assert.Contains(snapshot.Paragraphs, p => p.Text.Contains("正文第二段。"));

        var heading = snapshot.Paragraphs.Single(p => p.Text == "排版测试标题");
        Assert.Equal("黑体", heading.FarEast);
        Assert.Equal(16, heading.Size, 1);
        Assert.NotEqual(2, heading.UnitIndent, 1);

        var body = snapshot.Paragraphs.Single(p => p.Text == "正文第一段 多 空格");
        Assert.Equal("宋体", body.FarEast);
        Assert.Equal(12, body.Size, 1);
        Assert.Equal(2, body.UnitIndent, 1);
        Assert.Equal(1, body.SpacingRule);                 // 1.5 倍行距

        Assert.Equal(1, snapshot.WatermarkCount);
        Assert.Equal(5, snapshot.WatermarkWrap);           // 衬于文字下方

        var expectedWidth = 10 * 72f / 2.54f;
        Assert.InRange(snapshot.ImageWidth, expectedWidth - 1.5f, expectedWidth + 1.5f);
        Assert.InRange(snapshot.ImageHeight, snapshot.ImageWidth / 2f - 1.5f, snapshot.ImageWidth / 2f + 1.5f);
        Assert.Equal(-1, snapshot.ImageLock);

        Assert.Equal("网格型", snapshot.TableStyle);
    }
}
