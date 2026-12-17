using System.Runtime.InteropServices;
using System.Text.Json.Serialization;
using DocBatchMaster.Core;
using DocBatchMaster.Core.Interfaces;
using DocBatchMaster.Engines.Com;

namespace DocBatchMaster.Engines.Processors.Formatting;

public sealed class TableStyleOptions
{
    public static IReadOnlyList<string> FlagLabels { get; } = ["不修改", "启用", "关闭"];

    /// <summary>表格样式名（中文版可用"网格型"，英文版可用"Table Grid"，代码里会互相映射）。</summary>
    public string TableStyle { get; set; } = "网格型";

    /// <summary>是否处理嵌套表格（默认否，只处理顶层表格以保持旧行为）。</summary>
    public bool IncludeNestedTables { get; set; }

    /// <summary>是否启用首行强调。</summary>
    public bool? ApplyHeadingRows { get; set; }

    [JsonIgnore]
    public string HeadingRowsChoice
    {
        get => ChoiceLabel(ApplyHeadingRows);
        set => ApplyHeadingRows = ParseChoice(value);
    }

    /// <summary>是否启用末行强调。</summary>
    public bool? ApplyLastRow { get; set; }

    [JsonIgnore]
    public string LastRowChoice
    {
        get => ChoiceLabel(ApplyLastRow);
        set => ApplyLastRow = ParseChoice(value);
    }

    /// <summary>是否启用首列强调。</summary>
    public bool? ApplyFirstColumn { get; set; }

    [JsonIgnore]
    public string FirstColumnChoice
    {
        get => ChoiceLabel(ApplyFirstColumn);
        set => ApplyFirstColumn = ParseChoice(value);
    }

    /// <summary>是否启用末列强调。</summary>
    public bool? ApplyLastColumn { get; set; }

    [JsonIgnore]
    public string LastColumnChoice
    {
        get => ChoiceLabel(ApplyLastColumn);
        set => ApplyLastColumn = ParseChoice(value);
    }

    /// <summary>是否启用行条纹。</summary>
    public bool? ApplyRowBands { get; set; }

    [JsonIgnore]
    public string RowBandsChoice
    {
        get => ChoiceLabel(ApplyRowBands);
        set => ApplyRowBands = ParseChoice(value);
    }

    /// <summary>自动调整方式：不修改 / 按内容 / 按窗口。</summary>
    public string AutoFit { get; set; } = "不修改";

    private static string ChoiceLabel(bool? value) => value switch { true => "启用", false => "关闭", _ => "不修改" };

    private static bool? ParseChoice(string? value) => value switch { "启用" => true, "关闭" => false, _ => null };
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
        if (options.AutoFit?.Trim() is not ("不修改" or "按内容" or "按窗口" or ""))
            return Task.FromResult(ProcessResult.Fail("表格自动调整方式应为“不修改”“按内容”或“按窗口”"));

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
        var matched = 0;
        var formattingFailures = 0;
        for (var i = 1; i <= tables.Count; i++)
        {
            token.ThrowIfCancellationRequested();
            Word.Table table;
            try { table = rcws.Use(tables[i]); }
            catch (COMException) { continue; }

            var current = ReadStyleName(rcws, table);
            if (string.Equals(current, styleName, StringComparison.OrdinalIgnoreCase))
            {
                ApplyExtras(rcws, table, options, ref changed, ref formattingFailures);
                matched++;
                continue;
            }

            try
            {
                object styleValue = styleName;
                table.set_Style(ref styleValue);
                changed++;
                matched++;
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
                    matched++;
                }
                catch (COMException)
                {
                    failed++;
                }
            }
            if (matched > 0) ApplyExtras(rcws, table, options, ref changed, ref formattingFailures);
        }

        if (changed == 0 && failed > 0)
        {
            return ProcessResult.Fail(
                $"无法把表格样式设为「{requestedStyle}」，请换一个本机 Word / WPS 支持的表格样式名");
        }

        if (options.IncludeNestedTables)
        {
            // 顶层表格集合之外，再遍历每个表格的嵌套表格
            for (var i = 1; i <= tables.Count; i++)
            {
                token.ThrowIfCancellationRequested();
                Word.Table outer;
                try { outer = rcws.Use(tables[i]); }
                catch (COMException) { continue; }
                ApplyNested(rcws, outer, options, styleName, ref changed, ref failed, ref formattingFailures, token);
            }
        }

        var tableCount = matched > 0 ? matched : 0;
        var message = (tableCount > 0
                ? $"已统一 {tableCount} 个表格的样式为「{styleName}」"
                : changed > 0
                    ? $"已更新 {changed} 项表格格式（样式「{styleName}」）"
                    : $"表格样式已符合要求（{styleName}），文件未改动")
            + (failed > 0 ? $"（{failed} 个表格设置失败）" : string.Empty)
            + (formattingFailures > 0 ? $"（{formattingFailures} 项附加格式设置失败）" : string.Empty);
        return WordFormattingRunner.Finish(
            doc, changed > 0, message, $"表格样式已符合要求（{styleName}），文件未改动", context, trackRevisions);
    }

    private static void ApplyNested(
        ComScope rcws, Word.Table parent, TableStyleOptions options, string styleName,
        ref int changed, ref int failed, ref int formattingFailures, CancellationToken token)
    {
        int count;
        try { count = parent.Tables.Count; }
        catch (COMException) { return; }
        for (var j = 1; j <= count; j++)
        {
            token.ThrowIfCancellationRequested();
            try
            {
                var nested = rcws.Use(parent.Tables[j]);
                if (!string.Equals(ReadStyleName(rcws, nested), styleName, StringComparison.OrdinalIgnoreCase))
                {
                    try
                    {
                        object styleValue = styleName;
                        nested.set_Style(ref styleValue);
                        changed++;
                    }
                    catch (COMException) { failed++; }
                }
                ApplyExtras(rcws, nested, options, ref changed, ref formattingFailures);
            }
            catch (COMException) { failed++; }
        }
    }

    private static void ApplyExtras(ComScope rcws, Word.Table table, TableStyleOptions options, ref int changed, ref int failures)
    {
        // 每个属性独立 try：某个强调开关不受当前引擎支持时，不阻断其余设置的尝试与失败计数，绝不静默。
        var localChanged = 0;
        var localFailures = 0;
        void TrySet(Func<bool> condition, Action apply, Func<bool>? verify = null)
        {
            try
            {
                if (!condition()) return;
                apply();
                if (verify is not null && !verify())
                {
                    localFailures++;
                    return;
                }
                localChanged++;
            }
            catch (COMException)
            {
                localFailures++;
            }
        }

        TrySet(() => options.ApplyHeadingRows is { } heading && table.ApplyStyleHeadingRows != heading,
            () => table.ApplyStyleHeadingRows = options.ApplyHeadingRows!.Value,
            () => table.ApplyStyleHeadingRows == options.ApplyHeadingRows!.Value);
        TrySet(() => options.ApplyLastRow is { } lastRow && table.ApplyStyleLastRow != lastRow,
            () => table.ApplyStyleLastRow = options.ApplyLastRow!.Value,
            () => table.ApplyStyleLastRow == options.ApplyLastRow!.Value);
        TrySet(() => options.ApplyFirstColumn is { } firstColumn && table.ApplyStyleFirstColumn != firstColumn,
            () => table.ApplyStyleFirstColumn = options.ApplyFirstColumn!.Value,
            () => table.ApplyStyleFirstColumn == options.ApplyFirstColumn!.Value);
        TrySet(() => options.ApplyLastColumn is { } lastColumn && table.ApplyStyleLastColumn != lastColumn,
            () => table.ApplyStyleLastColumn = options.ApplyLastColumn!.Value,
            () => table.ApplyStyleLastColumn == options.ApplyLastColumn!.Value);
        TrySet(() => options.ApplyRowBands is { } rowBands && table.ApplyStyleRowBands != rowBands,
            () => table.ApplyStyleRowBands = options.ApplyRowBands!.Value,
            () => table.ApplyStyleRowBands == options.ApplyRowBands!.Value);

        switch (options.AutoFit?.Trim())
        {
            case "按内容":
            {
                // 已有自动调整时不重复写，保证重复运行幂等
                var already = table.AllowAutoFit && table.PreferredWidthType == Word.WdPreferredWidthType.wdPreferredWidthAuto;
                if (!already)
                {
                    try { table.AutoFitBehavior(Word.WdAutoFitBehavior.wdAutoFitContent); localChanged++; }
                    catch (COMException) { localFailures++; }
                }
                break;
            }
            case "按窗口":
            {
                // 按窗口调整后宽度类型为百分比（100%）；已是该状态时不再重复写入
                var already = table.PreferredWidthType == Word.WdPreferredWidthType.wdPreferredWidthPercent
                    && Math.Abs(table.PreferredWidth - 100f) < 0.5f;
                if (!already)
                {
                    try { table.AutoFitBehavior(Word.WdAutoFitBehavior.wdAutoFitWindow); localChanged++; }
                    catch (COMException) { localFailures++; }
                }
                break;
            }
        }
        changed += localChanged;
        failures += localFailures;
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
