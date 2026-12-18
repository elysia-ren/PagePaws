using System.Runtime.InteropServices;
using DocBatchMaster.Core;
using DocBatchMaster.Core.Interfaces;
using DocBatchMaster.Engines.Com;

namespace DocBatchMaster.Engines.Processors.Formatting;

public sealed class CleanupOptions
{
    public bool RemoveEmptyParagraphs { get; set; } = true;

    public bool TrimEdgeSpaces { get; set; } = true;

    public bool CollapseRepeatedSpaces { get; set; } = true;

    /// <summary>是否包含表格单元格内的段落（默认包含，保持旧版行为）。</summary>
    public bool IncludeTables { get; set; } = true;

    /// <summary>是否按指定段落样式过滤（空为不限）。</summary>
    public string OnlyStyleName { get; set; } = string.Empty;

    /// <summary>勾选后不处理标题段落（大纲级别 1–9）。</summary>
    public bool SkipHeadingStyles { get; set; }
}

/// <summary>
/// 清理空段落与多余空格：正文与表格单元格里的首尾空白、连续空格合并；
/// 空段落（含只有空白字符的段落）删除，但含图片/形状/域/分页符/分节符的段落一律跳过。
/// </summary>
public sealed class WordCleanupProcessor(WordComHost host) : FileProcessorBase<CleanupOptions>
{
    public override string Id => "word.cleanup";

    public override string Name => "清理空段落与多余空格";

    public override string Category => "Word 排版";

    public override string Description => "删除空段落（跳过含图片/分页/分节的段落），清理段首段尾空白并合并连续空格";

    public override IReadOnlySet<string> SupportedExtensions => WordFormattingRunner.WordDocumentExtensions;

    protected override Task<ProcessResult> ExecuteAsync(CleanupOptions options, FileContext context, CancellationToken token)
    {
        if (!options.RemoveEmptyParagraphs && !options.TrimEdgeSpaces && !options.CollapseRepeatedSpaces)
            return Task.FromResult(ProcessResult.Fail("至少勾选一项清理内容"));

        return WordFormattingRunner.RunAsync(host, context, token,
            (_, doc, rcws, t) => Process(options, doc, rcws, context, t));
    }

    private static ProcessResult Process(
        CleanupOptions options, Word.Document doc, ComScope rcws, FileContext context, CancellationToken token)
    {
        var trackRevisions = WordFormattingRunner.ReadTrackRevisions(doc);
        var spaceEdits = 0;
        var removedEmpty = 0;

        // 先用一次整篇文本扫描判断有没有空白/空段候选：真实语料绝大多数文档两者都没有，
        // 此时完全跳过逐段落 COM 往返（实测每段落读取要 ~7ms，65 段两遍就是 1 秒多）。
        var wholeText = string.Empty;
        try { wholeText = rcws.Use(doc.Content).Text ?? string.Empty; }
        catch (COMException) { wholeText = string.Empty; }
        var hasSpaceCandidates = (options.TrimEdgeSpaces || options.CollapseRepeatedSpaces) && HasSpaceCandidates(wholeText, options);
        var hasEmptyCandidates = options.RemoveEmptyParagraphs && HasEmptyCandidates(wholeText);

        if (hasSpaceCandidates)
            spaceEdits = CleanSpaces(doc, rcws, options, token);

        if (hasEmptyCandidates)
            removedEmpty = RemoveEmptyParagraphs(doc, rcws, options, token);

        var changed = spaceEdits > 0 || removedEmpty > 0;
        var message = $"已清理：删除空段落 {removedEmpty} 个，处理空白 {spaceEdits} 处";
        return WordFormattingRunner.Finish(
            doc, changed, message, "未发现可清理的空段落或多余空格，文件未改动", context, trackRevisions);
    }

    /// <summary>整篇文本里是否存在需要清理的段首段尾空白或连续空格的段落（保守判断，只用于跳过无用扫描）。</summary>
    private static bool HasSpaceCandidates(string wholeText, CleanupOptions options)
    {
        foreach (var raw in wholeText.Split('\r', '\a'))
        {
            var contentEnd = ContentEnd(raw);
            if (contentEnd <= 0) continue;
            var text = raw[..contentEnd];
            if (options.TrimEdgeSpaces && (IsTrimmable(text[0]) || IsTrimmable(text[^1]))) return true;
            if (options.CollapseRepeatedSpaces && HasRepeatedCollapsibleSpace(text)) return true;
        }
        return false;
    }

    /// <summary>整篇文本里是否存在空段落（只有空白字符的段落）。</summary>
    private static bool HasEmptyCandidates(string wholeText)
    {
        var pieces = wholeText.Split('\r');
        // 只有一个段落标记的文档（最后一段是必需的段落标记）不算可删空段。
        if (pieces.Length <= 2) return false;
        for (var i = 0; i < pieces.Length - 1; i++)
        {
            var text = pieces[i].TrimEnd('\a', '\x07');
            if (text.Length == 0) return true;
            var allTrimmable = true;
            foreach (var c in text)
            {
                if (!IsTrimmable(c)) { allTrimmable = false; break; }
            }
            if (allTrimmable) return true;
        }
        return false;
    }

    private static bool HasRepeatedCollapsibleSpace(string text)
    {
        for (var i = 1; i < text.Length; i++)
        {
            if (IsCollapsibleSpace(text[i]) && IsCollapsibleSpace(text[i - 1])) return true;
        }
        return false;
    }

    private static int CleanSpaces(Word.Document doc, ComScope rcws, CleanupOptions options, CancellationToken token)
    {
        var edits = new List<(int Start, int End)>();
        var styleName = options.OnlyStyleName?.Trim();
        var paragraphs = rcws.Use(doc.Paragraphs);
        var count = paragraphs.Count;

        for (var i = 1; i <= count; i++)
        {
            token.ThrowIfCancellationRequested();
            Word.Paragraph paragraph;
            try { paragraph = rcws.Use(paragraphs[i]); }
            catch (COMException) { continue; }

            Word.Range range;
            try { range = rcws.Use(paragraph.Range); }
            catch (COMException) { continue; }

            string text;
            try { text = range.Text ?? string.Empty; }
            catch (COMException) { continue; }

            if (!MatchesFilter(paragraph, range, rcws, options, styleName)) continue;
            var contentEnd = ContentEnd(text);
            if (contentEnd <= 0) continue;
            var start = range.Start;

            var lead = 0;
            var trailStart = contentEnd;
            var pending = new List<(int Start, int End)>();
            if (options.TrimEdgeSpaces)
            {
                while (lead < contentEnd && IsTrimmable(text[lead])) lead++;
                while (trailStart > lead && IsTrimmable(text[trailStart - 1])) trailStart--;
                if (lead > 0) pending.Add((start, start + lead));
                if (trailStart < contentEnd) pending.Add((start + trailStart, start + contentEnd));
            }

            if (options.CollapseRepeatedSpaces)
            {
                var p = lead;
                while (p < trailStart)
                {
                    if (IsCollapsibleSpace(text[p]))
                    {
                        var q = p + 1;
                        while (q < trailStart && IsCollapsibleSpace(text[q])) q++;
                        if (q - p >= 2) pending.Add((start + p + 1, start + q));    // 保留第一个空格
                        p = q;
                    }
                    else
                    {
                        p++;
                    }
                }
            }
            // 只有确实要改这个段落时才做昂贵的安全探测（Fields/InlineShapes/ShapeRange/Text 都是跨进程 COM 调用）；
            // 绝大多数段落没有任何空白问题，跳过探测避免每段白白多出上千次往返。
            if (pending.Count == 0) continue;
            if (!IsSafeForSpaceEdit(range, rcws, text)) continue;
            edits.AddRange(pending);
        }

        return ApplyDeletions(doc, rcws, edits, token);
    }

    private static int RemoveEmptyParagraphs(Word.Document doc, ComScope rcws, CleanupOptions options, CancellationToken token)
    {
        var removed = 0;
        var styleName = options.OnlyStyleName?.Trim();
        var paragraphs = rcws.Use(doc.Paragraphs);
        for (var i = paragraphs.Count; i >= 1; i--)
        {
            token.ThrowIfCancellationRequested();
            if (i > paragraphs.Count) i = paragraphs.Count;
            if (paragraphs.Count <= 1) break;

            Word.Paragraph paragraph;
            try { paragraph = rcws.Use(paragraphs[i]); }
            catch (COMException) { continue; }

            Word.Range range;
            try { range = rcws.Use(paragraph.Range); }
            catch (COMException) { continue; }

            if (!MatchesFilter(paragraph, range, rcws, options, styleName)) continue;
            if (!IsSafeToDeleteEmpty(range, rcws)) continue;
            try
            {
                if (i == paragraphs.Count && paragraphs.Count > 1)
                {
                    // 文档最后一个空段落：Word 必须保留最后一个段落标记，
                    // 直接删它的 Range 只会清空内容。这里删掉"前一段的段落标记 + 这个空段"，
                    // 把空段并入前一段（前一段的内容不动）。
                    var previous = rcws.Use(paragraphs[i - 1]);
                    var previousRange = rcws.Use(previous.Range);
                    // 只允许并入“没有被过滤/排除”的安全前一段：否则会把空段并在标题或含分节符/图片的前一段上，
                    // 改动被用户明确排除的段落结构。若前一段不满足条件，保留末尾空段（Word 必须保留最后一个段落标记）。
                    if (!MatchesFilter(previous, previousRange, rcws, options, styleName)) continue;
                    if (!IsSafeForTrailingMerge(previousRange, rcws)) continue;
                    if (InTable(previousRange)) continue;
                    var joinStart = previousRange.End - 1;
                    if (joinStart < previousRange.Start) continue;
                    var join = rcws.Use(doc.Range(joinStart, range.End));
                    join.Delete();
                }
                else
                {
                    range.Delete();
                }
                removed++;
            }
            catch (COMException) { /* 个别段落删不掉就留着 */ }
        }
        return removed;
    }

    private static bool MatchesFilter(
        Word.Paragraph paragraph, Word.Range range, ComScope rcws, CleanupOptions options, string? styleName)
    {
        if (!options.IncludeTables && InTable(range)) return false;
        if (options.SkipHeadingStyles && IsHeading(paragraph, rcws)) return false;
        if (!string.IsNullOrEmpty(styleName))
        {
            string? current = null;
            try { current = paragraph.get_Style() as string; }
            catch (COMException) { /* 读不到样式就按不匹配处理 */ }
            if (current is null)
            {
                try { current = rcws.Use((Word.Style)paragraph.get_Style()).NameLocal; }
                catch (COMException) { return false; }
            }
            if (!string.Equals(current, styleName, StringComparison.OrdinalIgnoreCase)) return false;
        }
        return true;
    }

    private static bool IsHeading(Word.Paragraph paragraph, ComScope rcws)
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

    private static int ApplyDeletions(Word.Document doc, ComScope rcws, List<(int Start, int End)> edits, CancellationToken token)
    {
        if (edits.Count == 0) return 0;

        // 从后往前删：后面的偏移变化不会影响前面还没删的区间
        edits.Sort((a, b) => b.Start.CompareTo(a.Start));
        var applied = 0;
        var lastStart = int.MaxValue;
        foreach (var (start, end) in edits)
        {
            token.ThrowIfCancellationRequested();
            if (end <= start || end > lastStart) continue;    // 掉过重叠区间（正常情况不会出现）

            try
            {
                var range = rcws.Use(doc.Range(start, end));
                range.Delete();
                applied++;
                lastStart = start;
            }
            catch (COMException) { /* 跳过删不掉的区间 */ }
        }
        return applied;
    }

    private static bool IsSafeForSpaceEdit(Word.Range range, ComScope rcws, string knownText)
    {
        try
        {
            var text = knownText;
            if (text.IndexOfAny(['\f', '\x0c', '\x01', '\x13', '\x14', '\x15']) >= 0) return false;
            if (rcws.Use(range.Fields).Count > 0) return false;
            if (rcws.Use(range.InlineShapes).Count > 0) return false;
            if (HasFloatingShapes(rcws, range)) return false;
            return true;
        }
        catch (COMException)
        {
            return false;
        }
    }

    private static bool IsSafeToDeleteEmpty(Word.Range range, ComScope rcws)
    {
        try
        {
            var text = range.Text ?? string.Empty;
            if (text.IndexOfAny(['\f', '\x0c', '\x01', '\x13', '\x14', '\x15']) >= 0) return false;
            var contentEnd = ContentEnd(text);
            for (var i = 0; i < contentEnd; i++)
            {
                if (!IsTrimmable(text[i])) return false;    // 有实际内容
            }

            // 先确认文本为空，再做表格/域/形状等昂贵的跨进程探测；有内容的段落直接跳过。
            if (InTable(range)) return false;
            if (rcws.Use(range.Fields).Count > 0) return false;
            if (rcws.Use(range.InlineShapes).Count > 0) return false;
            if (HasFloatingShapes(rcws, range)) return false;
            return true;
        }
        catch (COMException)
        {
            return false;
        }
    }

    private static bool HasFloatingShapes(ComScope rcws, Word.Range range)
    {
        try { return rcws.Use(range.ShapeRange).Count > 0; }
        catch (COMException) { return true; }    // 查不到形状时宁可不动
    }

    /// <summary>末尾空段并入前一段前，确认前一段没有分节符/分页/图片/形状/域等不能随意合并的内容。</summary>
    private static bool IsSafeForTrailingMerge(Word.Range range, ComScope rcws)
    {
        try
        {
            var text = range.Text ?? string.Empty;
            if (text.IndexOfAny(['\f', '\x0c', '\x01', '\x13', '\x14', '\x15']) >= 0) return false;
            if (rcws.Use(range.Fields).Count > 0) return false;
            if (rcws.Use(range.InlineShapes).Count > 0) return false;
            if (HasFloatingShapes(rcws, range)) return false;
            return true;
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

    private static int ContentEnd(string text)
    {
        var end = text.Length;
        while (end > 0 && text[end - 1] is '\r' or '\a' or '\x07') end--;
        return end;
    }

    private static bool IsTrimmable(char c) => c is ' ' or '\t' or '\u3000';

    private static bool IsCollapsibleSpace(char c) => c is ' ' or '\u3000';
}
