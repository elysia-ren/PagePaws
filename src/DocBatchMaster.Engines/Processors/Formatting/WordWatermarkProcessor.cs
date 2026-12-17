using System.Runtime.InteropServices;
using DocBatchMaster.Core;
using DocBatchMaster.Core.Interfaces;
using DocBatchMaster.Engines.Com;

namespace DocBatchMaster.Engines.Processors.Formatting;

public sealed class WatermarkOptions
{
    public static IReadOnlyList<string> PageScopeLabels { get; } = ["全部页", "仅首页", "仅偶数页", "仅奇偶页", "仅指定节"];

    /// <summary>文字水印内容（ImagePath 为空时使用）。</summary>
    public string Text { get; set; } = "内部资料";

    /// <summary>图片水印路径；非空时使用图片水印（留空则用文字水印）。</summary>
    public string ImagePath { get; set; } = string.Empty;

    public string FontName { get; set; } = "宋体";

    public double FontSize { get; set; } = 48;

    /// <summary>旋转角度（度）。</summary>
    public double Rotation { get; set; } = -30;

    /// <summary>图片水印宽度占页宽的百分比。</summary>
    public double ImageWidthPercent { get; set; } = 50;

    /// <summary>水印范围：全部页/仅首页/仅偶数页/仅指定节（1 起）。默认全部页（含奇偶页与首页，保持旧行为）。</summary>
    public string PageScope { get; set; } = "全部页";

    /// <summary>仅应用于指定节（当 PageScope 为“仅指定节”时使用，1 起）。</summary>
    public int SectionIndex { get; set; } = 1;

    /// <summary>删除文档中已有水印（本工具添加的 DBM_WATERMARK，以及 Word 内置水印形状）而不添加新水印。</summary>
    public bool DeleteExisting { get; set; }

    /// <summary>水印透明度（0–100，100 为完全不透明，默认 100 保持旧版外观）。</summary>
    public double TransparencyPercent { get; set; } = 100;
}

/// <summary>
/// 文字/图片水印：在每一节的页眉里用固定名称的形状实现（衬于文字下方）。
/// 先删掉同名旧水印再添加，所以重复处理不会叠加多层水印。
/// </summary>
public sealed class WordWatermarkProcessor(WordComHost host) : FileProcessorBase<WatermarkOptions>
{
    public const string WatermarkShapeName = "DBM_WATERMARK";

    public override string Id => "word.watermark";

    public override string Name => "添加文字/图片水印";

    public override string Category => "Word 排版";

    public override string Description => "在页眉添加文字或图片水印（衬于文字下方）；重复处理不会叠加";

    public override IReadOnlySet<string> SupportedExtensions => WordFormattingRunner.WordDocumentExtensions;

    protected override Task<ProcessResult> ExecuteAsync(WatermarkOptions options, FileContext context, CancellationToken token)
    {
        string? imagePath = null;
        if (!options.DeleteExisting && !string.IsNullOrWhiteSpace(options.ImagePath))
        {
            imagePath = Path.GetFullPath(options.ImagePath.Trim());
            if (!File.Exists(imagePath))
                return Task.FromResult(ProcessResult.Fail($"水印图片不存在：{imagePath}"));
        }
        else if (!options.DeleteExisting && string.IsNullOrWhiteSpace(options.Text))
        {
            return Task.FromResult(ProcessResult.Fail("水印文字不能为空，或者指定水印图片"));
        }

        if (!options.DeleteExisting && options.FontSize <= 0) return Task.FromResult(ProcessResult.Fail("水印字号必须大于 0"));
        if (!options.DeleteExisting && options.ImageWidthPercent is <= 0 or > 200) return Task.FromResult(ProcessResult.Fail("图片水印宽度百分比应在 1–200 之间"));
        if (options.TransparencyPercent is < 0 or > 100) return Task.FromResult(ProcessResult.Fail("水印透明度应在 0–100 之间"));
        var scope = options.PageScope?.Trim() ?? "全部页";
        if (!double.IsFinite(options.Rotation))
            return Task.FromResult(ProcessResult.Fail("水印旋转角度无效"));
        if (scope is not ("全部页" or "仅首页" or "仅偶数页" or "仅奇偶页" or "仅指定节"))
            return Task.FromResult(ProcessResult.Fail("水印页面范围应为“全部页”“仅首页”“仅偶数页”“仅奇偶页”或“仅指定节”"));
        if (scope == "仅指定节" && options.SectionIndex < 1)
            return Task.FromResult(ProcessResult.Fail("水印指定节序号必须大于等于 1"));

        return WordFormattingRunner.RunAsync(host, context, token,
            (_, doc, rcws, t) => Process(options, imagePath, doc, rcws, context, t));
    }

    private static ProcessResult Process(
        WatermarkOptions options, string? imagePath, Word.Document doc, ComScope rcws, FileContext context, CancellationToken token)
    {
        var trackRevisions = WordFormattingRunner.ReadTrackRevisions(doc);
        var sections = rcws.Use(doc.Sections);
        var added = 0;
        var removed = 0;
        var scope = options.PageScope?.Trim() ?? "全部页";
        if (scope == "仅指定节" && options.SectionIndex > sections.Count)
            return ProcessResult.Fail($"水印指定节序号超出范围：文档只有 {sections.Count} 节");
        if (scope == "全部页" || scope == "仅偶数页" || scope == "仅指定节")
        {
            // 说明：所有页面范围都以“节”为单位应用到该节对应的页眉层，Word 的页眉/页脚对象模型本身不提供“只给全局奇数页加水印”的开关
        }

        for (var s = 1; s <= sections.Count; s++)
        {
            token.ThrowIfCancellationRequested();
            if (scope == "仅指定节" && s != options.SectionIndex) continue;
            Word.Section section;
            try { section = rcws.Use(sections[s]); }
            catch (COMException) { continue; }

            var kinds = GetHeaderKinds(rcws, section, scope, s);
            foreach (var kind in kinds)
            {
                token.ThrowIfCancellationRequested();
                try
                {
                    var header = rcws.Use(section.Headers[kind]);
                    removed += RemoveExistingWatermarks(rcws, header);
                    if (!options.DeleteExisting)
                    {
                        AddWatermark(rcws, header, section, options, imagePath);
                        added++;
                    }
                }
                catch (COMException)
                {
                    // 某一节/某一类页眉不支持就跳过，其他页眉继续
                }
            }
        }

        if (options.DeleteExisting)
        {
            if (removed == 0)
                return ProcessResult.Ok("未找到已有的水印，文件未改动", context.WorkingPath);
            return WordFormattingRunner.Finish(doc, true, $"已删除 {removed} 个旧水印", string.Empty, context, trackRevisions);
        }
        if (added == 0)
        {
            return WordFormattingRunner.Finish(
                doc, false, string.Empty, "未找到可添加水印的页眉，文件未改动", context, trackRevisions);
        }

        var type = imagePath is null ? "文字水印" : "图片水印";
        var message = $"已添加{type}到 {added} 个页眉" + (removed > 0 ? $"（替换了 {removed} 个旧水印）" : string.Empty);
        return WordFormattingRunner.Finish(doc, true, message, string.Empty, context, trackRevisions);
    }

    internal static List<Word.WdHeaderFooterIndex> GetHeaderKinds(ComScope rcws, Word.Section section, string scope, int sectionIndex = 1)
    {
        var kinds = new List<Word.WdHeaderFooterIndex> { Word.WdHeaderFooterIndex.wdHeaderFooterPrimary };
        if (scope == "仅首页")
        {
            // “仅首页”指整篇文档的第一页，只在第一节设置首页页眉，不对后续每一节的首页重复加水印。
            if (sectionIndex != 1) return new List<Word.WdHeaderFooterIndex>();
            try { rcws.Use(section.PageSetup).DifferentFirstPageHeaderFooter = -1; }
            catch (COMException) { }
            return new List<Word.WdHeaderFooterIndex> { Word.WdHeaderFooterIndex.wdHeaderFooterFirstPage };
        }
        if (scope is "仅偶数页" or "仅奇偶页")
        {
            try { rcws.Use(section.PageSetup).OddAndEvenPagesHeaderFooter = -1; }
            catch (COMException) { }
            if (scope == "仅奇偶页")
                return new List<Word.WdHeaderFooterIndex>
                {
                    Word.WdHeaderFooterIndex.wdHeaderFooterPrimary,
                    Word.WdHeaderFooterIndex.wdHeaderFooterEvenPages,
                };
            return new List<Word.WdHeaderFooterIndex> { Word.WdHeaderFooterIndex.wdHeaderFooterEvenPages };
        }
        try
        {
            var setup = rcws.Use(section.PageSetup);
            if (setup.DifferentFirstPageHeaderFooter != 0)
                kinds.Add(Word.WdHeaderFooterIndex.wdHeaderFooterFirstPage);
            if (setup.OddAndEvenPagesHeaderFooter != 0)
                kinds.Add(Word.WdHeaderFooterIndex.wdHeaderFooterEvenPages);
        }
        catch (COMException)
        {
            // 读不到页面设置就只处理主页眉
        }
        return kinds;
    }

    private static int RemoveExistingWatermarks(ComScope rcws, Word.HeaderFooter header)
    {
        var removed = 0;
        try
        {
            if (!header.Exists) return 0;
            var shapes = rcws.Use(header.Shapes);
            var count = shapes.Count;
            for (var i = count; i >= 1; i--)
            {
                try
                {
                    object index = i;
                    var shape = rcws.Use(shapes.get_Item(ref index));
                    if (IsWatermarkShapeName(shape.Name))
                    {
                        shape.Delete();
                        removed++;
                    }
                }
                catch (COMException) { /* 单个形状删不掉就跳过 */ }
            }
        }
        catch (COMException)
        {
            // 页眉还不存在或形状集合不可访问
        }
        return removed;
    }

    /// <summary>本工具写入的形状名，以及 Word 内置水印（PowerPlusWaterMarkObject）的形状名。</summary>
    internal static bool IsWatermarkShapeName(string? name)
        => name == WatermarkShapeName
           || (name is not null && name.StartsWith("PowerPlusWaterMarkObject", StringComparison.OrdinalIgnoreCase));

    private static void AddWatermark(
        ComScope rcws, Word.HeaderFooter header, Word.Section section,
        WatermarkOptions options, string? imagePath)
    {
        var setup = rcws.Use(section.PageSetup);
        float pageWidth = setup.PageWidth;
        float pageHeight = setup.PageHeight;
        var anchor = rcws.Use(header.Range);
        var shapes = rcws.Use(header.Shapes);

        Word.Shape shape;
        if (imagePath is null)
        {
            shape = rcws.Use(shapes.AddTextEffect(
                Office.MsoPresetTextEffect.msoTextEffect1,
                options.Text,
                string.IsNullOrWhiteSpace(options.FontName) ? "宋体" : options.FontName,
                (float)options.FontSize,
                Office.MsoTriState.msoFalse,
                Office.MsoTriState.msoFalse,
                0f,
                0f,
                anchor));
        }
        else
        {
            shape = rcws.Use(shapes.AddPicture(
                imagePath,
                LinkToFile: false,
                SaveWithDocument: true,
                Anchor: anchor));
            shape.LockAspectRatio = Office.MsoTriState.msoTrue;
            shape.Width = pageWidth * (float)(options.ImageWidthPercent / 100.0);
        }

        shape.Name = WatermarkShapeName;
        shape.WrapFormat.Type = Word.WdWrapType.wdWrapBehind;
        shape.RelativeHorizontalPosition = Word.WdRelativeHorizontalPosition.wdRelativeHorizontalPositionPage;
        shape.RelativeVerticalPosition = Word.WdRelativeVerticalPosition.wdRelativeVerticalPositionPage;
        shape.Rotation = (float)options.Rotation;
        if (imagePath is null && options.TransparencyPercent < 100)
        {
            try
            {
                // Word/WPS 的 FillFormat.Transparency 是 0.0（不透明）–1.0（完全透明）的比例，不是 0–100。
                var fill = rcws.Use(shape.Fill);
                fill.Transparency = (float)((100 - options.TransparencyPercent) / 100.0);
            }
            catch (COMException) { /* 部分引擎不支持文字艺术字填充透明度 */ }
        }
        shape.Left = (pageWidth - shape.Width) / 2;
        shape.Top = (pageHeight - shape.Height) / 2;
    }
}
