using System.Text;
using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using DocBatchMaster.Core;
using DocBatchMaster.Core.Interfaces;

namespace DocBatchMaster.Engines.Processors.OpenXml;

public sealed class OpenXmlReplaceOptions
{
    public string FindText { get; set; } = string.Empty;

    public string ReplaceText { get; set; } = string.Empty;

    public bool MatchCase { get; set; }

    public bool MatchWholeWord { get; set; }
}

/// <summary>
/// 极速纯文本替换：直接用 OpenXML 改 .docx 的正文主部件（含表格和正文里的文本框段落），
/// 不启动文档引擎。不含页眉页脚、脚注尾注、批注；不处理加密/旧格式。
/// 段内文本被拆成多个 run 时按段内拼接后的偏移匹配，替换文本放在命中起点所在的 run 里，
/// 尽量保留原有字符格式。
/// </summary>
public sealed class OpenXmlFastReplaceProcessor : FileProcessorBase<OpenXmlReplaceOptions>, IFileParallelism
{
    /// <summary>OpenXML 处理器无共享可变状态，可按文件并行；实际并行度由调度器取所有步骤的最小值。</summary>
    public int ParallelFileCount => Environment.ProcessorCount;

    public override string Id => "openxml.fast_replace";

    public override string Name => "极速纯文本替换（OpenXML）";

    public override string Category => "OpenXML 处理";

    public override string Description => "直接改写 .docx 正文主部件（含表格/正文内文本框），速度极快；不含页眉页脚、脚注尾注、批注";

    public override IReadOnlySet<string> SupportedExtensions { get; } =
        new HashSet<string>(StringComparer.OrdinalIgnoreCase) { ".docx" };

    protected override Task<ProcessResult> ExecuteAsync(OpenXmlReplaceOptions options, FileContext context, CancellationToken token)
    {
        if (string.IsNullOrEmpty(options.FindText))
            return Task.FromResult(ProcessResult.Fail("查找内容不能为空"));

        return Task.FromResult(OpenXmlSupport.Edit(context.WorkingPath, document =>
        {
            var body = document.MainDocumentPart?.Document?.Body;
            if (body is null) return (ProcessResult.Fail("文档缺少正文主部件"), false);

            var replaced = 0;
            foreach (var paragraph in body.Descendants<Paragraph>())
            {
                token.ThrowIfCancellationRequested();
                replaced += ReplaceInParagraph(paragraph, options);
            }

            return replaced == 0
                ? (ProcessResult.Ok("未找到匹配内容，文件未改动", context.WorkingPath), false)
                : (ProcessResult.Ok($"已替换 {replaced} 处", context.WorkingPath), true);
        }, OpenXmlValidationScope.MainDocument, token));
    }

    /// <summary>返回替换次数。</summary>
    internal static int ReplaceInParagraph(Paragraph paragraph, OpenXmlReplaceOptions options)
    {
        if (string.IsNullOrEmpty(options.FindText)) return 0;
        if (options.ReplaceText is not null && options.ReplaceText.Any(c => c is '\t' or '\r' or '\n' or '\a' or '\0' or '\x13' or '\x14' or '\x15'))
        {
            // 纯文本路线不把控制字符直接写进 w:t（会显示为非法字符或破坏结构）；
            // 需要制表符/换行/段落标记请用「全文档深度查找替换」。
            return 0;
        }

        var replacedTotal = 0;
        foreach (var nodes in CollectTextSegments(paragraph))
        {
            replacedTotal += ReplaceInSegment(nodes, options);
        }
        return replacedTotal;
    }

    private static int ReplaceInSegment(List<TextNode> nodes, OpenXmlReplaceOptions options)
    {
        if (nodes.Count == 0) return 0;
        var combined = string.Concat(nodes.Select(n => n.Node.Text));
        var comparison = options.MatchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
        var matches = new List<(int Start, int End)>();
        var searchFrom = 0;
        while (searchFrom <= combined.Length - options.FindText.Length)
        {
            var index = combined.IndexOf(options.FindText, searchFrom, comparison);
            if (index < 0) break;

            if (!options.MatchWholeWord || IsWholeWord(combined, index, options.FindText.Length))
            {
                matches.Add((index, index + options.FindText.Length));
                searchFrom = index + options.FindText.Length;
            }
            else
            {
                searchFrom = index + 1;
            }
        }

        if (matches.Count == 0) return 0;

        foreach (var node in nodes)
        {
            var original = node.Node.Text ?? string.Empty;
            var nodeStart = node.Start;
            var nodeEnd = node.Start + original.Length;
            if (nodeEnd <= nodeStart)
            {
                if (original.Length == 0) continue;
            }

            // 没有任何片段碰到这个 Text 节点就跳过，保持原 XML 不动
            if (!matches.Any(m => m.Start < nodeEnd && m.End > nodeStart)) continue;

            var builder = new StringBuilder(original.Length);
            var matchIndex = 0;
            while (matchIndex < matches.Count && matches[matchIndex].End <= nodeStart) matchIndex++;

            var position = 0;
            while (position < original.Length)
            {
                var global = nodeStart + position;
                if (matchIndex < matches.Count)
                {
                    var match = matches[matchIndex];
                    if (global == match.Start)
                    {
                        builder.Append(options.ReplaceText);
                    }
                    if (global >= match.Start && global < match.End)
                    {
                        position++;
                        continue;    // 命中范围内的原字符全部丢弃
                    }
                    if (global >= match.End)
                    {
                        matchIndex++;
                        continue;
                    }
                }

                builder.Append(original[position]);
                position++;
            }

            var updated = builder.ToString();
            node.Node.Text = updated;
            if (updated.Length > 0 && (char.IsWhiteSpace(updated[0]) || char.IsWhiteSpace(updated[^1])))
                node.Node.Space = SpaceProcessingModeValues.Preserve;
        }

        return matches.Count;
    }

    private sealed record TextNode(Text Node, int Start, int Length);

    /// <summary>
    /// 按文档顺序收集属于当前段落自己的 Text 节点，并在制表符、换行、分页、非文本节点处切断为独立可匹配段：
    /// 不能把“AL” + 制表符 + “PHA” 拼成 “ALPHA” 造成跨结构误匹配。
    /// 嵌套段落（文本框里的段落）不归外层段落，由主循环单独处理。
    /// </summary>
    private static List<List<TextNode>> CollectTextSegments(Paragraph paragraph)
    {
        var segments = new List<List<TextNode>>();
        var current = new List<TextNode>();
        var offset = 0;

        void CutSegment()
        {
            if (current.Count > 0)
            {
                segments.Add(current);
                current = new List<TextNode>();
            }
        }

        void Walk(OpenXmlElement element)
        {
            foreach (var child in element.ChildElements)
            {
                if (child is Paragraph) continue;     // 嵌套段落（如文本框）
                if (child is Text text)
                {
                    var length = text.Text?.Length ?? 0;
                    current.Add(new TextNode(text, offset, length));
                    if (length > 0) offset += length;
                    continue;
                }
                if (child is TabChar or Break or CarriageReturn
                    or SymbolChar or NoBreakHyphen or SoftHyphen or Drawing or Picture or EmbeddedObject
                    or FootnoteReference or EndnoteReference)
                {
                    CutSegment();
                    continue;
                }
                if (child is DeletedText or FieldCode or DeletedFieldCode or PositionalTab or DeletedRun)
                {
                    CutSegment();
                    continue;
                }
                if (child is InsertedRun)
                {
                    // 插入修订里的 w:t 仍按可见文本处理，但修订边界本身不切断段落内可见文字
                }
                if (child.HasChildren) Walk(child);
            }
        }

        Walk(paragraph);
        CutSegment();
        return segments;
    }

    private static bool IsWholeWord(string text, int start, int length)
    {
        var before = start > 0 ? text[start - 1] : ' ';
        var after = start + length < text.Length ? text[start + length] : ' ';
        return !IsWordChar(before) && !IsWordChar(after);
    }

    private static bool IsWordChar(char c) => char.IsLetterOrDigit(c) || c == '_';
}
