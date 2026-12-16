using System.Runtime.InteropServices;
using DocBatchMaster.Core;
using DocBatchMaster.Core.Interfaces;
using DocBatchMaster.Engines.Com;

namespace DocBatchMaster.Engines.Processors.Formatting;

public sealed class ImageWidthOptions
{
    /// <summary>统一后的图片宽度（厘米）。</summary>
    public double WidthCm { get; set; } = 12;

    /// <summary>宽度已经小于目标值的图片不放大。</summary>
    public bool DontEnlargeSmallImages { get; set; } = true;

    /// <summary>是否处理浮动（非嵌入式）图片（默认否，旧版行为只处理嵌入式图片）。</summary>
    public bool IncludeFloatingImages { get; set; }

    /// <summary>忽略小于该宽度（磅）的图片；0 表示不忽略。</summary>
    public double IgnoreSmallerThanPoints { get; set; }
}

/// <summary>统一正文中嵌入式图片的宽度：锁定纵横比，小图可不放大。</summary>
public sealed class WordImageWidthProcessor(WordComHost host) : FileProcessorBase<ImageWidthOptions>
{
    private const float PointsPerCm = 72f / 2.54f;

    public override string Id => "word.image_width";

    public override string Name => "统一图片宽度";

    public override string Category => "Word 排版";

    public override string Description => "统一正文中嵌入式图片的宽度（锁定纵横比；可选择小图不放大）";

    public override IReadOnlySet<string> SupportedExtensions => WordFormattingRunner.WordDocumentExtensions;

    protected override Task<ProcessResult> ExecuteAsync(ImageWidthOptions options, FileContext context, CancellationToken token)
    {
        if (options.WidthCm <= 0)
            return Task.FromResult(ProcessResult.Fail("图片宽度必须大于 0 厘米"));
        if (options.WidthCm > 200)
            return Task.FromResult(ProcessResult.Fail("图片宽度过大（最多 200 厘米）"));
        if (options.IgnoreSmallerThanPoints < 0)
            return Task.FromResult(ProcessResult.Fail("图片忽略尺寸不能为负数"));

        return WordFormattingRunner.RunAsync(host, context, token,
            (_, doc, rcws, t) => Process(options, doc, rcws, context, t));
    }

    private static ProcessResult Process(
        ImageWidthOptions options, Word.Document doc, ComScope rcws, FileContext context, CancellationToken token)
    {
        var trackRevisions = WordFormattingRunner.ReadTrackRevisions(doc);
        var shapes = rcws.Use(doc.InlineShapes);
        var count = shapes.Count;
        if (count == 0)
        {
            return WordFormattingRunner.Finish(
                doc, false, string.Empty, "未找到嵌入式图片，文件未改动", context, trackRevisions);
        }

        var targetPoints = (float)(options.WidthCm * PointsPerCm);
        var resized = 0;
        var aspectAdjusted = 0;
        var skippedSmall = 0;
        var skippedTooSmall = 0;
        var floatingProcessed = 0;
        var floatingFailed = 0;

        for (var i = 1; i <= count; i++)
        {
            token.ThrowIfCancellationRequested();
            Word.InlineShape shape;
            try { shape = rcws.Use(shapes[i]); }
            catch (COMException) { continue; }

            try
            {
                if (shape.LockAspectRatio != Office.MsoTriState.msoTrue)
                {
                    shape.LockAspectRatio = Office.MsoTriState.msoTrue;
                    aspectAdjusted++;
                }

                var currentWidth = shape.Width;
                if (options.IgnoreSmallerThanPoints > 0 && currentWidth < options.IgnoreSmallerThanPoints)
                {
                    skippedTooSmall++;
                    continue;
                }
                if (options.DontEnlargeSmallImages && currentWidth <= targetPoints + 0.01f)
                {
                    skippedSmall++;
                    continue;
                }
                if (Math.Abs(currentWidth - targetPoints) <= 0.01f) continue;

                shape.Width = targetPoints;
                resized++;
            }
            catch (COMException)
            {
                // 个别图片不支持缩放就跳过
            }
        }

        if (options.IncludeFloatingImages)
        {
            var floatingShapes = rcws.Use(doc.Shapes);
            var shapeCount = floatingShapes.Count;
            for (var i = 1; i <= shapeCount; i++)
            {
                token.ThrowIfCancellationRequested();
                try
                {
                    object key = i;
                    var shape = rcws.Use(floatingShapes.get_Item(ref key));
                    // 水印形状（固定名称）和组合/画布形状不是图片，跳过
                    if (shape.Name == WordWatermarkProcessor.WatermarkShapeName) continue;
                    if (shape.Type != Office.MsoShapeType.msoPicture && shape.Type != Office.MsoShapeType.msoLinkedPicture) continue;
                    var currentWidth = shape.Width;
                    if (options.IgnoreSmallerThanPoints > 0 && currentWidth < options.IgnoreSmallerThanPoints) continue;
                    if (shape.LockAspectRatio != Office.MsoTriState.msoTrue)
                    {
                        shape.LockAspectRatio = Office.MsoTriState.msoTrue;
                        aspectAdjusted++;
                    }
                    if (options.DontEnlargeSmallImages && currentWidth <= targetPoints + 0.01f) continue;
                    if (Math.Abs(currentWidth - targetPoints) <= 0.01f) { floatingProcessed++; continue; }
                    shape.Width = targetPoints;
                    resized++;
                    floatingProcessed++;
                }
                catch (COMException)
                {
                    floatingFailed++;
                }
            }
        }

        var details = new List<string>();
        if (resized > 0) details.Add($"统一 {resized} 张嵌入式图片宽度为 {options.WidthCm:0.##} 厘米");
        if (aspectAdjusted > 0) details.Add($"锁定 {aspectAdjusted} 张图片的纵横比");
        if (skippedSmall > 0) details.Add($"{skippedSmall} 张小图未放大");
        if (skippedTooSmall > 0) details.Add($"{skippedTooSmall} 张小于忽略阈值");
        if (floatingProcessed > 0) details.Add($"另处理 {floatingProcessed} 张浮动图片");
        if (floatingFailed > 0) details.Add($"{floatingFailed} 张浮动图片处理失败");
        var changed = resized > 0 || aspectAdjusted > 0;
        var message = changed
            ? "已" + string.Join("，", details)
            : "图片宽度与纵横比已符合要求，文件未改动";
        return WordFormattingRunner.Finish(doc, changed, message, "图片宽度已符合要求，文件未改动", context, trackRevisions);
    }
}
