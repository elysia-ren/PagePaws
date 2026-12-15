using System.Runtime.InteropServices;
using DocBatchMaster.Core;
using DocBatchMaster.Core.Interfaces;
using DocBatchMaster.Engines.Com;

namespace DocBatchMaster.Engines.Processors.Formatting;

public sealed class TableStyleOptions
{
    /// <summary>表格样式名（中文版可用"网格型"，英文版可用"Table Grid"，代码里会互相映射）。</summary>
    public string TableStyle { get; set; } = "网格型";
}

/// <summary>把文档里所有表格统一为指定样式（Table.Style；Word/WPS 都没有 StyleName 属性）。</summary>
public sealed class WordTableStyleProcessor(WordComHost host) : FileProcessorBase<TableStyleOptions>
{
    public override string Id => "word.table_style";

    public override string Name => "统一表格样式";

    public override string Category => "Word 排版";

    public override string Description => "把正文中的表格统一为指定表格样式（默认网格型，兼容中英文样式名）";

    public override IReadOnlySet<string> SupportedExtensions => WordFormattingRunner.WordDocumentExtensions;

    protected override Task<ProcessResult> ExecuteAsync(TableStyleOptions options, FileContext context, CancellationToken token)
    {
        if (string.IsNullOrWhiteSpace(options.TableStyle))
            return Task.FromResult(ProcessResult.Fail("表格样式名不能为空"));

        return WordFormattingRunner.RunAsync(host, context, token,
            (_, doc, rcws, t) => Process(options, doc, rcws, context, t));
    }

    private static ProcessResult Process(
        TableStyleOptions options, Word.Document doc, ComScope rcws, FileContext context, CancellationToken token)
    {
        var trackRevisions = WordFormattingRunner.ReadTrackRevisions(doc);
        var tables = rcws.Use(doc.Tables);
        if (tables.Count == 0)
        {
            return WordFormattingRunner.Finish(
                doc, false, string.Empty, "未找到表格，文件未改动", context, trackRevisions);
        }

        var requestedStyle = options.TableStyle.Trim();
        var styleName = ResolveStyleName(rcws, doc, requestedStyle);
        if (styleName is null)
        {
            return ProcessResult.Fail(
                $"找不到表格样式「{requestedStyle}」；请使用本机 Word / WPS 中存在的表格样式名（如 网格型 / Table Grid）");
        }

        var changed = 0;
        var failed = 0;
        for (var i = 1; i <= tables.Count; i++)
        {
            token.ThrowIfCancellationRequested();
            Word.Table table;
            try { table = rcws.Use(tables[i]); }
            catch (COMException) { continue; }

            var current = ReadStyleName(rcws, table);
            if (string.Equals(current, styleName, StringComparison.OrdinalIgnoreCase)) continue;

            try
            {
                object styleValue = styleName;
                table.set_Style(ref styleValue);
                changed++;
            }
            catch (COMException)
            {
                // 个别表格不接受字符串样式名时，退回传 Style 对象
                try
                {
                    var style = rcws.Use(doc.Styles[styleName]);
                    object styleObject = style;
                    table.set_Style(ref styleObject);
                    changed++;
                }
                catch (COMException)
                {
                    failed++;
                }
            }
        }

        if (changed == 0 && failed > 0)
        {
            return ProcessResult.Fail(
                $"无法把表格样式设为「{requestedStyle}」，请换一个本机 Word / WPS 支持的表格样式名");
        }

        var message = $"已统一 {changed} 个表格的样式为「{styleName}」"
            + (failed > 0 ? $"（{failed} 个表格设置失败）" : string.Empty);
        return WordFormattingRunner.Finish(
            doc, changed > 0, message, $"表格样式已符合要求（{styleName}），文件未改动", context, trackRevisions);
    }

    /// <summary>
    /// 本机 Word 的内置样式名随界面语言变化：中文版叫"网格型"，英文版叫"Table Grid"。
    /// 先在文档样式集合里按请求名找，找不到再试中英文别名。
    /// </summary>
    private static string? ResolveStyleName(ComScope rcws, Word.Document doc, string requested)
    {
        var candidates = new List<string> { requested };
        foreach (var alias in Aliases(requested))
        {
            if (!candidates.Contains(alias, StringComparer.OrdinalIgnoreCase)) candidates.Add(alias);
        }

        var styles = rcws.Use(doc.Styles);
        var count = styles.Count;
        var available = new List<string>();
        for (var i = 1; i <= count; i++)
        {
            try
            {
                var style = rcws.Use(styles[i]);
                var name = style.NameLocal;
                if (string.IsNullOrEmpty(name)) continue;
                available.Add(name);
                foreach (var candidate in candidates)
                {
                    if (string.Equals(name, candidate, StringComparison.OrdinalIgnoreCase))
                        return name;
                }
            }
            catch (COMException) { /* 个别样式读不到名字就跳过 */ }
        }

        // 找不到时由调用方报错；不把未知名字直接交给引擎，避免某些引擎静默接受。
        return null;
    }

    private static IEnumerable<string> Aliases(string name)
    {
        yield return name switch
        {
            "网格型" => "Table Grid",
            "Table Grid" => "网格型",
            "网格型 1" => "Grid 1",
            "Grid 1" => "网格型 1",
            "网格型 2" => "Grid 2",
            "Grid 2" => "网格型 2",
            "普通表格" => "Table Normal",
            "Table Normal" or "Normal Table" => "普通表格",
            "表格主题" => "Table Theme",
            "Table Theme" => "表格主题",
            "彩色型 1" => "Colorful List",
            _ => string.Empty,
        };
        // 常见的中文样式名也可以直接带上英文候选
        if (name.StartsWith("网格型", StringComparison.Ordinal))
            yield return "Table Grid";
    }

    private static string ReadStyleName(ComScope rcws, Word.Table table)
    {
        try
        {
            var styleValue = table.get_Style();
            if (styleValue is string text) return text;
            if (styleValue is Word.Style style)
            {
                var local = rcws.Use(style);
                return local.NameLocal;
            }
            return Convert.ToString(styleValue) ?? string.Empty;
        }
        catch (COMException)
        {
            return string.Empty;
        }
    }
}
