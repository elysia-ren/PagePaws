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

/// <summary>统一正文与表格段落的字体（中西文分开设置）、字号、首行缩进与行距；标题样式可跳过。</summary>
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
        var paragraphs = rcws.Use(doc.Paragraphs);
        var count = paragraphs.Count;
        var changed = 0;
        var skippedHeadings = 0;

        for (var i = 1; i <= count; i++)
        {
            token.ThrowIfCancellationRequested();

            Word.Paragraph paragraph;
            try { paragraph = rcws.Use(paragraphs[i]); }
            catch (COMException) { continue; }

            if (options.SkipHeadingStyles && IsHeading(paragraph))
            {
                skippedHeadings++;
                continue;
            }

            Word.Range range;
            try { range = rcws.Use(paragraph.Range); }
            catch (COMException) { continue; }

            string text;
            try { text = range.Text ?? string.Empty; }
            catch (COMException) { continue; }
            if (text.TrimEnd('\r', '\a', '\x07').Length == 0) continue;    // 空段落不处理
            if (!options.ApplyToTables && InTable(range)) continue;

            try
            {
                if (ApplyToParagraph(rcws, range, options)) changed++;
            }
            catch (COMException)
            {
                // 个别段落不支持某个属性就跳过，不影响其他段落
            }
        }

        var message = $"已统一 {changed} 个段落的格式" + (skippedHeadings > 0 ? $"（跳过 {skippedHeadings} 个标题段落）" : string.Empty);
        return WordFormattingRunner.Finish(
            doc, changed > 0, message, "段落格式已符合要求，文件未改动", context, trackRevisions);
    }

    private static bool ApplyToParagraph(ComScope rcws, Word.Range range, UnifyFormatOptions options)
    {
        var changed = false;

        var font = rcws.Use(range.Font);
        if (!string.IsNullOrWhiteSpace(options.FontNameFarEast) && font.NameFarEast != options.FontNameFarEast)
        {
            font.NameFarEast = options.FontNameFarEast;
            changed = true;
        }
        if (!string.IsNullOrWhiteSpace(options.FontNameAscii) && font.NameAscii != options.FontNameAscii)
        {
            font.NameAscii = options.FontNameAscii;
            changed = true;
        }
        if (options.FontSize > 0 && Math.Abs(font.Size - options.FontSize) > 0.01)
        {
            font.Size = (float)options.FontSize;
            changed = true;
        }

        var format = rcws.Use(range.ParagraphFormat);

        if (options.FirstLineIndentChars > 0)
        {
            var currentUnit = format.CharacterUnitFirstLineIndent;
            // 设了字符单位缩进后，Word 会把 FirstLineIndent 折算成磅值（2 字符 12 磅 → 24），
            // 所以只按 CharacterUnitFirstLineIndent 判断是否已统一。
            if (Math.Abs(currentUnit - options.FirstLineIndentChars) > 0.01)
            {
                format.CharacterUnitFirstLineIndent = (float)options.FirstLineIndentChars;
                changed = true;
            }
        }

        if (options.LineSpacingMultiple > 0 && ApplyLineSpacing(format, options.LineSpacingMultiple))
            changed = true;

        if (options.SpaceBefore > 0 && Math.Abs(format.SpaceBefore - options.SpaceBefore) > 0.01)
        {
            format.SpaceBefore = (float)options.SpaceBefore;
            changed = true;
        }
        if (options.SpaceAfter > 0 && Math.Abs(format.SpaceAfter - options.SpaceAfter) > 0.01)
        {
            format.SpaceAfter = (float)options.SpaceAfter;
            changed = true;
        }
        var desiredAlignment = options.Alignment?.Trim() switch
        {
            "左对齐" => Word.WdParagraphAlignment.wdAlignParagraphLeft,
            "居中" => Word.WdParagraphAlignment.wdAlignParagraphCenter,
            "右对齐" => Word.WdParagraphAlignment.wdAlignParagraphRight,
            "两端对齐" => Word.WdParagraphAlignment.wdAlignParagraphJustify,
            _ when options.Alignment is null || options.Alignment.Trim().Length == 0 || options.Alignment.Trim() == "不修改" => (Word.WdParagraphAlignment?)null,
            _ => (Word.WdParagraphAlignment?)null,
        };
        if (desiredAlignment is { } alignment && format.Alignment != alignment)
        {
            format.Alignment = alignment;
            changed = true;
        }

        return changed;
    }

    private static bool ApplyLineSpacing(Word.ParagraphFormat format, double multiple)
    {
        Word.WdLineSpacing rule;
        float spacing;
        if (Math.Abs(multiple - 1.0) < 0.01)
        {
            rule = Word.WdLineSpacing.wdLineSpaceSingle;
            spacing = 12;
        }
        else if (Math.Abs(multiple - 1.5) < 0.01)
        {
            rule = Word.WdLineSpacing.wdLineSpace1pt5;
            spacing = 18;
        }
        else if (Math.Abs(multiple - 2.0) < 0.01)
        {
            rule = Word.WdLineSpacing.wdLineSpaceDouble;
            spacing = 24;
        }
        else
        {
            rule = Word.WdLineSpacing.wdLineSpaceMultiple;
            spacing = (float)(12 * multiple);
        }

        var currentRule = format.LineSpacingRule;
        var currentSpacing = format.LineSpacing;
        var needsRule = currentRule != rule;
        var needsSpacing = rule == Word.WdLineSpacing.wdLineSpaceMultiple && Math.Abs(currentSpacing - spacing) > 0.01;
        if (!needsRule && !needsSpacing) return false;

        format.LineSpacingRule = rule;
        if (rule == Word.WdLineSpacing.wdLineSpaceMultiple) format.LineSpacing = spacing;
        return true;
    }

    private static bool IsHeading(Word.Paragraph paragraph)
    {
        try
        {
            return (int)paragraph.OutlineLevel < (int)Word.WdOutlineLevel.wdOutlineLevelBodyText;
        }
        catch (COMException)
        {
            return false;
        }
    }

    private static bool InTable(Word.Range range)
    {
        try { return Convert.ToBoolean(range.Information[Word.WdInformation.wdWithInTable]); }
        catch (Exception ex) when (ex is COMException or InvalidCastException or FormatException) { return true; }
    }
}
