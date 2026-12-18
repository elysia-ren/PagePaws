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
/// 因此把正文按标题位置切成若干连续区间，每个区间用一次 Range 设置；标题从不被写入，
/// 也就不需要“先改再恢复”，混合 Run 的标题格式天然保持原样。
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
        var contentStart = content.Start;
        var contentEnd = content.End;

        // 一次遍历段落实体，只读大纲级别，得到需要保护的标题区间；其余工作全部是区间级的少量 COM 调用。
        var protectedRanges = new List<(int Start, int End)>();
        var paragraphs = rcws.Use(content.Paragraphs);
        var count = paragraphs.Count;
        var headingCount = 0;
        for (var i = 1; i <= count; i++)
        {
            token.ThrowIfCancellationRequested();
            Word.Paragraph paragraph;
            try { paragraph = rcws.Use(paragraphs[i]); }
            catch (COMException) { continue; }
            bool isHeading;
            try { isHeading = (int)paragraph.OutlineLevel < (int)Word.WdOutlineLevel.wdOutlineLevelBodyText; }
            catch (COMException) { isHeading = false; }
            // 两项设置互不覆盖：先看“不处理表格”（不管是不是标题），再看“跳过标题”。
            int paragraphStart = 0, paragraphEnd = 0;
            var haveRange = false;
            if (!options.ApplyToTables)
            {
                try
                {
                    var range = rcws.Use(paragraph.Range);
                    if (InTable(range)) { protectedRanges.Add((range.Start, range.End)); continue; }
                    paragraphStart = range.Start;
                    paragraphEnd = range.End;
                    haveRange = true;
                }
                catch (COMException) { }
            }
            if (!isHeading) continue;

            headingCount++;
            if (!options.SkipHeadingStyles) continue;      // 用户明确要求标题也参与统一
            try
            {
                if (haveRange)
                {
                    protectedRanges.Add((paragraphStart, paragraphEnd));
                }
                else
                {
                    var range = rcws.Use(paragraph.Range);
                    protectedRanges.Add((range.Start, range.End));
                }
            }
            catch (COMException) { }
        }
        protectedRanges.Sort((a, b) => a.Start.CompareTo(b.Start));

        // 逐区间：先判断是否需要改（读），需要时才写；没有需要改的区间时完全不保存。
        var changedSegments = 0;
        var start = contentStart;
        foreach (var (protectedStart, protectedEnd) in protectedRanges.Append((contentEnd, contentEnd)))
        {
            if (protectedStart > start)
                changedSegments += ProcessSegment(rcws, doc, start, protectedStart, options, token) ? 1 : 0;
            start = Math.Max(start, protectedEnd);
        }
        if (start < contentEnd)
            changedSegments += ProcessSegment(rcws, doc, start, contentEnd, options, token) ? 1 : 0;

        var headingNote = options.SkipHeadingStyles && headingCount > 0 ? $"（跳过 {headingCount} 个标题段落）" : string.Empty;
        var message = changedSegments > 0
            ? $"已统一段落格式{headingNote}"
            : $"段落格式已符合要求{headingNote}，文件未改动";
        return WordFormattingRunner.Finish(
            doc, changedSegments > 0, message, "段落格式已符合要求，文件未改动", context, trackRevisions);
    }

    /// <summary>处理 [start, end) 区间；返回是否真的写入。</summary>
    private static bool ProcessSegment(
        ComScope rcws, Word.Document doc, int start, int end, UnifyFormatOptions options, CancellationToken token)
    {
        token.ThrowIfCancellationRequested();
        Word.Range range;
        try { range = rcws.Use(doc.Range(start, end)); }
        catch (COMException) { return false; }
        bool needsChange;
        try { needsChange = NeedsChange(rcws, range, options); }
        catch (COMException) { needsChange = true; }     // 读不到就尝试写，由写入阶段再决定
        if (!needsChange) return false;
        try
        {
            ApplyToRange(rcws, range, options);
            return true;
        }
        catch (COMException) { return false; }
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
}
