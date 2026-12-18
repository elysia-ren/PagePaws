using System.Runtime.InteropServices;
using DocBatchMaster.Core;
using DocBatchMaster.Core.Interfaces;
using DocBatchMaster.Engines.Com;

namespace DocBatchMaster.Engines.Processors.Formatting;

public sealed class UnifyFormatOptions
{
    public string FontNameFarEast { get; set; } = "宋体";

    public string FontNameAscii { get; set; } = "Times New Roman";

    public double FontSize { get; set; } = 12;

    /// <summary>首行缩进（按字符计），0 表示不修改。</summary>
    public double FirstLineIndentChars { get; set; } = 2;

    /// <summary>行距倍数，0 表示不修改；1/1.5/2 用内置行距规则，其余用多倍行距。</summary>
    public double LineSpacingMultiple { get; set; } = 1.5;

    /// <summary>按段落大纲级别识别标题（1–9 级），标题段落跳过。</summary>
    public bool SkipHeadingStyles { get; set; } = true;

    /// <summary>是否同时处理表格内段落（默认是）。</summary>
    public bool ApplyToTables { get; set; } = true;

    /// <summary>段前间距（磅，0 表示不修改）。</summary>
    public double SpaceBefore { get; set; }

    /// <summary>段后间距（磅，0 表示不修改）。</summary>
    public double SpaceAfter { get; set; }

    /// <summary>段落对齐：不修改/左对齐/居中/右对齐/两端对齐。</summary>
    public string Alignment { get; set; } = "不修改";
}

/// <summary>
/// 统一正文与表格段落的字体（中西文分开设置）、字号、首行缩进与行距；标题样式可跳过。
/// 性能要点：Word 自动化的瓶颈是跨进程 COM 往返（实测 8 页 65 段逐段落读格式要 1–4 秒），
/// 因此默认走“整篇 Range 一次设置、标题段落之后恢复”的快路径，只在极少数场景退回逐段落处理。
/// </summary>
public sealed class WordUnifyFormatProcessor(WordComHost host) : FileProcessorBase<UnifyFormatOptions>
{
    public override string Id => "word.unify_format";

    public override string Name => "统一字体与段落格式";

    public override string Category => "Word 排版";

    public override string Description => "统一正文/表格段落的中西文字体、字号、首行缩进（字符单位）与行距；可跳过标题样式";

    public override IReadOnlySet<string> SupportedExtensions => WordFormattingRunner.WordDocumentExtensions;

    protected override Task<ProcessResult> ExecuteAsync(UnifyFormatOptions options, FileContext context, CancellationToken token)
    {
        if (string.IsNullOrWhiteSpace(options.FontNameFarEast) && string.IsNullOrWhiteSpace(options.FontNameAscii)
            && options.FontSize <= 0 && options.FirstLineIndentChars <= 0 && options.LineSpacingMultiple <= 0
            && options.SpaceBefore <= 0 && options.SpaceAfter <= 0
            && options.Alignment is "不修改" or "" or null)
            return Task.FromResult(ProcessResult.Fail("至少设置一项要统一的格式"));
        if (options.FontSize < 0 || options.FirstLineIndentChars < 0 || options.LineSpacingMultiple < 0
            || options.SpaceBefore < 0 || options.SpaceAfter < 0)
            return Task.FromResult(ProcessResult.Fail("字号、首行缩进、行距和段前/段后间距不能为负数"));
        if ((options.Alignment?.Trim() ?? string.Empty) is not ("" or "不修改" or "左对齐" or "居中" or "右对齐" or "两端对齐"))
            return Task.FromResult(ProcessResult.Fail("段落对齐方式应为“不修改”“左对齐”“居中”“右对齐”或“两端对齐”"));

        return WordFormattingRunner.RunAsync(host, context, token,
            (_, doc, rcws, t) => Process(options, doc, rcws, context, t));
    }

    private static ProcessResult Process(
        UnifyFormatOptions options, Word.Document doc, ComScope rcws, FileContext context, CancellationToken token)
    {
        var trackRevisions = WordFormattingRunner.ReadTrackRevisions(doc);
        var content = rcws.Use(doc.Content);

        // 快路径：默认同时处理正文和表格。一次整篇 Range 设置，再恢复标题段落原格式。
        if (options.ApplyToTables)
        {
            var headings = new List<HeadingSnapshot>();
            var nonHeadingNeedsChange = false;
            var allParagraphs = rcws.Use(doc.Content.Paragraphs);
            var totalParagraphs = allParagraphs.Count;
            for (var i = 1; i <= totalParagraphs; i++)
            {
                token.ThrowIfCancellationRequested();
                Word.Paragraph paragraph;
                try { paragraph = rcws.Use(allParagraphs[i]); }
                catch (COMException) { continue; }
                bool isHeading;
                try { isHeading = (int)paragraph.OutlineLevel < (int)Word.WdOutlineLevel.wdOutlineLevelBodyText; }
                catch (COMException) { isHeading = false; }
                if (isHeading)
                {
                    if (!options.SkipHeadingStyles) continue;
                    try
                    {
                        var snapshot = HeadingSnapshot.Capture(rcws, rcws.Use(paragraph.Range), options);
                        if (snapshot is not null) headings.Add(snapshot);
                    }
                    catch (COMException) { }
                    continue;
                }
                if (nonHeadingNeedsChange) continue;        // 已经确定要改，继续只收集标题快照
                try
                {
                    var range = rcws.Use(paragraph.Range);
                    var text = range.Text ?? string.Empty;
                    if (text.TrimEnd('\r', '\a', '\x07').Length == 0) continue;
                    nonHeadingNeedsChange = NeedsChange(rcws, range, options);
                }
                catch (COMException) { }
            }
            var nonHeadingCount = Math.Max(0, totalParagraphs - headings.Count);
            var needsChange = headings.Count == 0 && totalParagraphs <= 0
                ? RangeNeedsChange(rcws, content, options)
                : nonHeadingNeedsChange;
            if (!needsChange)
            {
                return WordFormattingRunner.Finish(
                    doc, false, string.Empty, "段落格式已符合要求，文件未改动", context, trackRevisions);
            }

            ApplyToRange(rcws, content, options);
            foreach (var heading in headings) heading.Restore(rcws, doc);
            var note = headings.Count > 0 ? $"（跳过 {headings.Count} 个标题段落）" : string.Empty;
            _ = nonHeadingCount;
            return WordFormattingRunner.Finish(
                doc, true, $"已统一 {Math.Max(1, nonHeadingCount)} 个段落的格式{note}", string.Empty, context, trackRevisions);
        }

        // 慢路径（仅当用户关闭“处理表格”时）：逐段落处理正文，跳过标题与表格内段落。
        var changed = 0;
        var skippedHeadings = 0;
        var paragraphs = rcws.Use(content.Paragraphs);
        var count = paragraphs.Count;
        for (var i = 1; i <= count; i++)
        {
            token.ThrowIfCancellationRequested();
            Word.Paragraph paragraph;
            try { paragraph = rcws.Use(paragraphs[i]); }
            catch (COMException) { continue; }
            bool isHeading;
            try { isHeading = (int)paragraph.OutlineLevel < (int)Word.WdOutlineLevel.wdOutlineLevelBodyText; }
            catch (COMException) { isHeading = false; }
            if (isHeading) { skippedHeadings++; continue; }
            Word.Range range;
            try { range = rcws.Use(paragraph.Range); }
            catch (COMException) { continue; }
            string text;
            try { text = range.Text ?? string.Empty; }
            catch (COMException) { continue; }
            if (text.TrimEnd('\r', '\a', '\x07').Length == 0) continue;
            if (InTable(range)) continue;
            try
            {
                if (!RangeNeedsChange(rcws, range, options)) continue;
                ApplyToRange(rcws, range, options);
                changed++;
            }
            catch (COMException) { }
        }
        var message = $"已统一 {changed} 个段落的格式" + (skippedHeadings > 0 ? $"（跳过 {skippedHeadings} 个标题段落）" : string.Empty);
        return WordFormattingRunner.Finish(
            doc, changed > 0, message, "段落格式已符合要求，文件未改动", context, trackRevisions);
    }

    private static int CountParagraphs(ComScope rcws, Word.Range range)
    {
        try { return rcws.Use(range.Paragraphs).Count; }
        catch (COMException) { return 1; }
    }

    private static bool RangeNeedsChange(ComScope rcws, Word.Range range, UnifyFormatOptions options)
    {
        try { return NeedsChange(rcws, range, options); }
        catch (COMException) { return true; }       // 读不到就按需要改处理，交给写入阶段再定
    }

    /// <summary>有标题时：只要找到一个非标题段落不符合就直接返回 true，不必扫描全部段落。</summary>
    private static bool AnyNonHeadingNeedsChange(ComScope rcws, Word.Document doc, UnifyFormatOptions options, CancellationToken token)
    {
        var paragraphs = rcws.Use(doc.Content.Paragraphs);
        var count = paragraphs.Count;
        for (var i = 1; i <= count; i++)
        {
            token.ThrowIfCancellationRequested();
            Word.Paragraph paragraph;
            try { paragraph = rcws.Use(paragraphs[i]); }
            catch (COMException) { continue; }
            try
            {
                if ((int)paragraph.OutlineLevel < (int)Word.WdOutlineLevel.wdOutlineLevelBodyText) continue;
                var range = rcws.Use(paragraph.Range);
                var text = range.Text ?? string.Empty;
                if (text.TrimEnd('\r', '\a', '\x07').Length == 0) continue;
                if (NeedsChange(rcws, range, options)) return true;
            }
            catch (COMException) { }
        }
        return false;
    }

    private static List<HeadingSnapshot> CaptureHeadings(ComScope rcws, Word.Document doc, UnifyFormatOptions options, CancellationToken token)
    {
        var result = new List<HeadingSnapshot>();
        var paragraphs = rcws.Use(doc.Content.Paragraphs);
        var count = paragraphs.Count;
        for (var i = 1; i <= count; i++)
        {
            token.ThrowIfCancellationRequested();
            Word.Paragraph paragraph;
            try { paragraph = rcws.Use(paragraphs[i]); }
            catch (COMException) { continue; }
            bool isHeading;
            try { isHeading = (int)paragraph.OutlineLevel < (int)Word.WdOutlineLevel.wdOutlineLevelBodyText; }
            catch (COMException) { isHeading = false; }
            if (!isHeading) continue;
            try
            {
                var snapshot = HeadingSnapshot.Capture(rcws, rcws.Use(paragraph.Range), options);
                if (snapshot is not null) result.Add(snapshot);
            }
            catch (COMException) { }
        }
        return result;
    }

    private static bool NeedsChange(ComScope rcws, Word.Range range, UnifyFormatOptions options)
    {
        var font = rcws.Use(range.Font);
        if (!string.IsNullOrWhiteSpace(options.FontNameFarEast) && font.NameFarEast != options.FontNameFarEast) return true;
        if (!string.IsNullOrWhiteSpace(options.FontNameAscii) && font.NameAscii != options.FontNameAscii) return true;
        if (options.FontSize > 0 && Math.Abs(font.Size - options.FontSize) > 0.01) return true;
        var format = rcws.Use(range.ParagraphFormat);
        if (options.FirstLineIndentChars > 0 && Math.Abs(format.CharacterUnitFirstLineIndent - options.FirstLineIndentChars) > 0.01) return true;
        if (options.LineSpacingMultiple > 0)
        {
            var (rule, spacing) = DesiredLineSpacing(options.LineSpacingMultiple);
            if (format.LineSpacingRule != rule) return true;
            if (rule == Word.WdLineSpacing.wdLineSpaceMultiple && Math.Abs(format.LineSpacing - spacing) > 0.01) return true;
        }
        if (options.SpaceBefore > 0 && Math.Abs(format.SpaceBefore - options.SpaceBefore) > 0.01) return true;
        if (options.SpaceAfter > 0 && Math.Abs(format.SpaceAfter - options.SpaceAfter) > 0.01) return true;
        if (DesiredAlignment(options.Alignment) is { } alignment && format.Alignment != alignment) return true;
        return false;
    }

    private static void ApplyToRange(ComScope rcws, Word.Range range, UnifyFormatOptions options)
    {
        var font = rcws.Use(range.Font);
        if (!string.IsNullOrWhiteSpace(options.FontNameFarEast)) font.NameFarEast = options.FontNameFarEast;
        if (!string.IsNullOrWhiteSpace(options.FontNameAscii)) font.NameAscii = options.FontNameAscii;
        if (options.FontSize > 0) font.Size = (float)options.FontSize;

        var format = rcws.Use(range.ParagraphFormat);
        if (options.FirstLineIndentChars > 0) format.CharacterUnitFirstLineIndent = (float)options.FirstLineIndentChars;
        if (options.LineSpacingMultiple > 0)
        {
            var (rule, spacing) = DesiredLineSpacing(options.LineSpacingMultiple);
            format.LineSpacingRule = rule;
            if (rule == Word.WdLineSpacing.wdLineSpaceMultiple) format.LineSpacing = spacing;
        }
        if (options.SpaceBefore > 0) format.SpaceBefore = (float)options.SpaceBefore;
        if (options.SpaceAfter > 0) format.SpaceAfter = (float)options.SpaceAfter;
        if (DesiredAlignment(options.Alignment) is { } alignment) format.Alignment = alignment;
    }

    private static (Word.WdLineSpacing Rule, float Spacing) DesiredLineSpacing(double multiple)
    {
        if (Math.Abs(multiple - 1.0) < 0.01) return (Word.WdLineSpacing.wdLineSpaceSingle, 12);
        if (Math.Abs(multiple - 1.5) < 0.01) return (Word.WdLineSpacing.wdLineSpace1pt5, 18);
        if (Math.Abs(multiple - 2.0) < 0.01) return (Word.WdLineSpacing.wdLineSpaceDouble, 24);
        return (Word.WdLineSpacing.wdLineSpaceMultiple, (float)(12 * multiple));
    }

    private static Word.WdParagraphAlignment? DesiredAlignment(string? alignment) => alignment?.Trim() switch
    {
        "左对齐" => Word.WdParagraphAlignment.wdAlignParagraphLeft,
        "居中" => Word.WdParagraphAlignment.wdAlignParagraphCenter,
        "右对齐" => Word.WdParagraphAlignment.wdAlignParagraphRight,
        "两端对齐" => Word.WdParagraphAlignment.wdAlignParagraphJustify,
        _ => null,
    };

    private static bool InTable(Word.Range range)
    {
        try { return Convert.ToBoolean(range.Information[Word.WdInformation.wdWithInTable]); }
        catch (Exception ex) when (ex is COMException or InvalidCastException or FormatException) { return true; }
    }

    /// <summary>记录标题段落原有的字体/段落格式；整篇设置后按记录恢复，标题内容不受影响。</summary>
    private sealed class HeadingSnapshot
    {
        private readonly int _start, _end;
        private readonly string? _farEast, _ascii;
        private readonly float _size;
        private readonly float _indent;
        private readonly int _lineRule;
        private readonly float _lineSpacing, _spaceBefore, _spaceAfter;
        private readonly int _alignment;
        private readonly bool _hasSize, _hasIndent, _hasLine, _hasBefore, _hasAfter, _hasAlignment;

        private HeadingSnapshot(int start, int end, string? farEast, string? ascii, bool hasSize, float size,
            bool hasIndent, float indent, bool hasLine, int lineRule, float lineSpacing,
            bool hasBefore, float spaceBefore, bool hasAfter, float spaceAfter, bool hasAlignment, int alignment)
        {
            _start = start; _end = end; _farEast = farEast; _ascii = ascii;
            _hasSize = hasSize; _size = size; _hasIndent = hasIndent; _indent = indent;
            _hasLine = hasLine; _lineRule = lineRule; _lineSpacing = lineSpacing;
            _hasBefore = hasBefore; _spaceBefore = spaceBefore; _hasAfter = hasAfter; _spaceAfter = spaceAfter;
            _hasAlignment = hasAlignment; _alignment = alignment;
        }

        public static HeadingSnapshot? Capture(ComScope rcws, Word.Range range, UnifyFormatOptions options)
        {
            try
            {
                var font = rcws.Use(range.Font);
                var format = rcws.Use(range.ParagraphFormat);
                return new HeadingSnapshot(
                    range.Start, range.End,
                    !string.IsNullOrWhiteSpace(options.FontNameFarEast) ? (string)font.NameFarEast : null,
                    !string.IsNullOrWhiteSpace(options.FontNameAscii) ? (string)font.NameAscii : null,
                    options.FontSize > 0, options.FontSize > 0 ? (float)font.Size : 0,
                    options.FirstLineIndentChars > 0, options.FirstLineIndentChars > 0 ? (float)format.CharacterUnitFirstLineIndent : 0,
                    options.LineSpacingMultiple > 0, options.LineSpacingMultiple > 0 ? (int)format.LineSpacingRule : 0,
                    options.LineSpacingMultiple > 0 ? (float)format.LineSpacing : 0,
                    options.SpaceBefore > 0, options.SpaceBefore > 0 ? (float)format.SpaceBefore : 0,
                    options.SpaceAfter > 0, options.SpaceAfter > 0 ? (float)format.SpaceAfter : 0,
                    DesiredAlignment(options.Alignment) is not null, DesiredAlignment(options.Alignment) is not null ? (int)format.Alignment : 0);
            }
            catch (COMException) { return null; }
        }

        public void Restore(ComScope rcws, Word.Document doc)
        {
            try
            {
                var range = rcws.Use(doc.Range(_start, _end));
                var font = rcws.Use(range.Font);
                if (_farEast is not null) font.NameFarEast = _farEast;
                if (_ascii is not null) font.NameAscii = _ascii;
                if (_hasSize) font.Size = _size;
                var format = rcws.Use(range.ParagraphFormat);
                if (_hasIndent) format.CharacterUnitFirstLineIndent = _indent;
                if (_hasLine)
                {
                    format.LineSpacingRule = (Word.WdLineSpacing)_lineRule;
                    if ((Word.WdLineSpacing)_lineRule == Word.WdLineSpacing.wdLineSpaceMultiple) format.LineSpacing = _lineSpacing;
                }
                if (_hasBefore) format.SpaceBefore = _spaceBefore;
                if (_hasAfter) format.SpaceAfter = _spaceAfter;
                if (_hasAlignment) format.Alignment = (Word.WdParagraphAlignment)_alignment;
            }
            catch (COMException) { /* 个别标题无法恢复时保留已统一格式，不影响其他段落 */ }
        }
    }
}
