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
        var floatingShapes = rcws.Use(doc.Shapes);
        var floatingShapeCount = floatingShapes.Count;
        if (count == 0 && (!options.IncludeFloatingImages || floatingShapeCount == 0))
        {
            return WordFormattingRunner.Finish(
                doc, false, string.Empty, "未找到嵌入式图片，文件未改动", context, trackRevisions);
        }

        var targetPoints = (float)(options.WidthCm * PointsPerCm);
        var resized = 0;
        var inlineResized = 0;
        var floatingResized = 0;
        var aspectAdjusted = 0;
        var skippedSmall = 0;
        var skippedTooSmall = 0;
        var floatingProcessed = 0;
        var floatingFailed = 0;
        var inlineFailed = 0;

        for (var i = 1; i <= count; i++)
        {
            token.ThrowIfCancellationRequested();
            Word.InlineShape shape;
            try { shape = rcws.Use(shapes[i]); }
            catch (COMException) { continue; }

            try
            {
                // 先按原宽度过滤：被忽略的小图不做任何修改（连纵横比锁也不改）
                var currentWidth = shape.Width;
                if (options.IgnoreSmallerThanPoints > 0 && currentWidth < options.IgnoreSmallerThanPoints)
                {
                    skippedTooSmall++;
                    continue;
                }
                if (shape.LockAspectRatio != Office.MsoTriState.msoTrue)
                {
                    shape.LockAspectRatio = Office.MsoTriState.msoTrue;
                    aspectAdjusted++;
                }
                // 默认“小图不放大”保持旧版行为：不放大，但锁定纵横比并计入实际改动
                if (options.DontEnlargeSmallImages && currentWidth <= targetPoints + 0.01f)
                {
                    skippedSmall++;
                    continue;
                }
                if (Math.Abs(currentWidth - targetPoints) <= 0.01f) continue;

                shape.Width = targetPoints;
                resized++;
                inlineResized++;
            }
            catch (COMException)
            {
                inlineFailed++;
            }
        }

        if (options.IncludeFloatingImages)
        {
            for (var i = 1; i <= floatingShapeCount; i++)
            {
                token.ThrowIfCancellationRequested();
                try
                {
                    object key = i;
                    var shape = rcws.Use(floatingShapes.get_Item(ref key));
                    // 水印形状和组合/画布形状不是图片，跳过
                    if (WordWatermarkProcessor.IsWatermarkShapeName(shape.Name)) continue;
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
                    floatingResized++;
                    floatingProcessed++;
                }
                catch (COMException)
                {
                    floatingFailed++;
                }
            }
        }

        var details = new List<string>();
        if (inlineResized > 0) details.Add($"统一 {inlineResized} 张嵌入式图片宽度为 {options.WidthCm:0.##} 厘米");
        if (floatingResized > 0) details.Add($"统一 {floatingResized} 张浮动图片宽度为 {options.WidthCm:0.##} 厘米");
        if (aspectAdjusted > 0) details.Add($"锁定 {aspectAdjusted} 张图片的纵横比");
        if (skippedSmall > 0) details.Add($"{skippedSmall} 张小图未放大");
        if (skippedTooSmall > 0) details.Add($"{skippedTooSmall} 张小于忽略阈值");
        if (floatingProcessed > 0 && floatingResized == 0) details.Add($"另有 {floatingProcessed} 张浮动图片已符合要求");
        if (floatingFailed > 0) details.Add($"{floatingFailed} 张浮动图片处理失败");
        if (inlineFailed > 0) details.Add($"{inlineFailed} 张嵌入式图片处理失败");
        var changed = resized > 0 || aspectAdjusted > 0;
        // 被忽略的小图不应计入“已符合要求”的成功结论；有失败时保留“文件未改动”说明
        var anySkipped = skippedSmall > 0 || skippedTooSmall > 0 || floatingFailed > 0 || inlineFailed > 0;
        var unchangedMessage = anySkipped
            ? "图片宽度未改动：" + string.Join("，", details)
            : "图片宽度已符合要求，文件未改动";
        if (!changed)
            return WordFormattingRunner.Finish(doc, false, string.Empty, unchangedMessage, context, trackRevisions);
        var message = "已" + string.Join("，", details);
        return WordFormattingRunner.Finish(doc, true, message, string.Empty, context, trackRevisions);
    }
}
