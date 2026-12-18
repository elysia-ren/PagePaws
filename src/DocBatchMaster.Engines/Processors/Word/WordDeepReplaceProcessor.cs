using System.Runtime.InteropServices;
using DocBatchMaster.Core;
using DocBatchMaster.Core.Interfaces;
using DocBatchMaster.Engines.Com;

namespace DocBatchMaster.Engines.Processors.DocEngine;

/// <summary>深度查找替换的参数（界面按这个类型找 DataTemplate）。</summary>
public sealed class ReplaceOptions
{
    public string FindText { get; set; } = string.Empty;

    public string ReplaceText { get; set; } = string.Empty;

    public bool MatchCase { get; set; }

    public bool MatchWholeWord { get; set; }

    /// <summary>使用 Word 通配符（? * [] 等）；与“全字匹配”互斥。</summary>
    public bool UseWildcards { get; set; }

    /// <summary>区分全角/半角（Word 的 MatchByte），默认与旧版行为一致。</summary>
    public bool MatchByte { get; set; } = true;

    /// <summary>查找范围：正文。</summary>
    public bool SearchBody { get; set; } = true;

    /// <summary>查找范围：页眉页脚。</summary>
    public bool SearchHeadersFooters { get; set; } = true;

    /// <summary>查找范围：脚注尾注。</summary>
    public bool SearchNotes { get; set; } = true;

    /// <summary>查找范围：批注。</summary>
    public bool SearchComments { get; set; } = true;

    /// <summary>查找范围：文本框/形状（含组合、画布、页眉页脚里的形状）。</summary>
    public bool SearchShapes { get; set; } = true;

    /// <summary>格式条件：字体名（空为不限）。</summary>
    public string FormatFontName { get; set; } = string.Empty;

    /// <summary>格式条件：字号（磅，0 为不限）。</summary>
    public double FormatFontSize { get; set; }

    /// <summary>格式条件：只查找加粗文本。</summary>
    public bool OnlyBold { get; set; }

    /// <summary>格式条件：只查找倾斜文本。</summary>
    public bool OnlyItalic { get; set; }

    /// <summary>格式条件：段落样式名（空为不限）。</summary>
    public string FormatStyleName { get; set; } = string.Empty;

    /// <summary>
    /// 多规则：每行一条，格式为“查找内容=>替换内容”或“查找内容&lt;TAB&gt;替换内容”。
    /// 非空时忽略上方的单个 FindText/ReplaceText。
    /// </summary>
    public string RulesText { get; set; } = string.Empty;
}

/// <summary>
/// 全文档深度查找替换：正文、页眉页脚、脚注尾注、批注、文本框，
/// 以及页眉页脚里和组合/画布形状里的文本。未命中时不保存。
/// </summary>
public sealed class WordDeepReplaceProcessor(WordComHost host) : FileProcessorBase<ReplaceOptions>
{
    private const int MsoGroup = 6;      // Office.MsoShapeType.msoGroup
    private const int MsoCanvas = 20;    // Office.MsoShapeType.msoCanvas
    private const int MaxShapeDepth = 16; // 防止损坏/恶意文档的深层嵌套或循环引用把宿主递归到栈溢出
    private const string SentinelPassword = "dbm-no-prompt";

    private static readonly Word.WdHeaderFooterIndex[] HeaderFooterKinds =
    [
        Word.WdHeaderFooterIndex.wdHeaderFooterPrimary,
        Word.WdHeaderFooterIndex.wdHeaderFooterFirstPage,
        Word.WdHeaderFooterIndex.wdHeaderFooterEvenPages,
    ];

    public override string Id => "word.deep_replace";

    public override string Name => "全文档深度查找替换";

    public override string Category => "Word 处理";

    public override string Description => "正文、页眉页脚、脚注尾注、批注、文本框（含页眉页脚里的和组合/画布形状里的），保留原格式";

    public override IReadOnlySet<string> SupportedExtensions { get; } =
        new HashSet<string>(StringComparer.OrdinalIgnoreCase) { ".doc", ".docx", ".docm", ".rtf" };

    protected override Task<ProcessResult> ExecuteAsync(ReplaceOptions options, FileContext context, CancellationToken token)
    {
        if (!TryBuildRules(options, out var rules, out var ruleError))
            return Task.FromResult(ProcessResult.Fail(ruleError));
        if (options.UseWildcards && options.MatchWholeWord)
            return Task.FromResult(ProcessResult.Fail("“使用通配符”与“全字匹配”不能同时开启"));
        if (!options.SearchBody && !options.SearchHeadersFooters && !options.SearchNotes
            && !options.SearchComments && !options.SearchShapes)
            return Task.FromResult(ProcessResult.Fail("至少选择一个查找范围"));
        if (!double.IsFinite(options.FormatFontSize) || options.FormatFontSize < 0)
            return Task.FromResult(ProcessResult.Fail("格式条件中的字号必须是非负数（0 表示不限）"));

        if (EngineFilePreflight.Check(context.WorkingPath) is { } problem)
            return Task.FromResult(problem);

        return host.RunAsync((handle, t) => ReplaceAll(handle, options, rules, context, t), token);
    }

    private sealed record FindRule(string Find, string Replace);

    private static bool TryBuildRules(ReplaceOptions options, out List<FindRule> rules, out string error)
    {
        rules = new List<FindRule>();
        error = string.Empty;
        if (!string.IsNullOrWhiteSpace(options.RulesText))
        {
            var lines = options.RulesText.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
            for (var i = 0; i < lines.Length; i++)
            {
                var line = lines[i];
                if (string.IsNullOrWhiteSpace(line)) continue;
                var separator = line.IndexOf("=>", StringComparison.Ordinal);
                int delimiterLength = 2;
                if (separator < 0)
                {
                    separator = line.IndexOf('\t');
                    delimiterLength = 1;
                }
                if (separator < 0)
                {
                    error = $"多规则第 {i + 1} 行格式不正确，应为“查找内容=>替换内容”或“查找内容<TAB>替换内容”";
                    return false;
                }
                var find = line[..separator];
                var replace = line[(separator + delimiterLength)..];
                if (find.Length == 0)
                {
                    error = $"多规则第 {i + 1} 行的查找内容不能为空";
                    return false;
                }
                rules.Add(new FindRule(find, replace));
            }
            if (rules.Count == 0)
            {
                error = "多规则内容为空";
                return false;
            }
            return true;
        }

        if (string.IsNullOrEmpty(options.FindText))
        {
            error = "查找内容不能为空";
            return false;
        }
        rules.Add(new FindRule(options.FindText, options.ReplaceText));
        return true;
    }

    private static ProcessResult ReplaceAll(
        EngineHandle handle, ReplaceOptions options, IReadOnlyList<FindRule> rules, FileContext context, CancellationToken token)
    {
        var rcws = new ComScope();
        try
        {
            var app = handle.App;
            var docs = rcws.Use(app.Documents);
            // 三条实测得出的约束（见 docs/引擎兼容性记录.md 第三节）：
            //   1) 不要传 Visible:false——用 Visible:false 打开的文档，页眉形状的 Type/TextFrame 会 E_FAIL；
            //   2) 页眉形状用强类型 Word.Shape 访问；
            //   3) 只结束命令行带 /Automation 的引擎进程由 WordComHost 负责，这里只专心处理文档。
            var doc = rcws.Use(docs.Open(
                context.WorkingPath,
                ConfirmConversions: false,
                ReadOnly: false,
                AddToRecentFiles: false,
                PasswordDocument: SentinelPassword,
                NoEncodingDialog: true));
            try
            {
                var trackRevisions = false;
                try { trackRevisions = doc.TrackRevisions; } catch (COMException) { /* 读不到不影响替换 */ }

                var replaced = 0;
                _unknownCount = false;

                // 1) 所有文字故事：正文、脚注、尾注、批注、页眉页脚、文本框（用 foreach + NextStoryRange 串联）
                var stories = rcws.Use(doc.StoryRanges);
                foreach (var story in rcws.Enumerate<Word.Range>(stories))
                {
                    token.ThrowIfCancellationRequested();
                    var current = rcws.Use(story);
                    while (current is not null)
                    {
                        token.ThrowIfCancellationRequested();
                        if (ShouldSearchStory(current, options))
                        {
                            foreach (var rule in rules)
                            {
                                token.ThrowIfCancellationRequested();
                                replaced += ReplaceIn(rcws, current, options, rule, token);
                            }
                        }
                        current = rcws.UseOrNull(current.NextStoryRange);
                    }
                }

                // 2) 形状里的文字：正文里的，以及每一节每一类页眉页脚里的（StoryRanges 不保证覆盖到）
                if (options.SearchShapes)
                {
                    ReplaceInShapes(rcws, rcws.Use(doc.Shapes), options, rules, ref replaced, token);

                    var sections = rcws.Use(doc.Sections);
                    for (var s = 1; s <= sections.Count; s++)
                    {
                        token.ThrowIfCancellationRequested();
                        var section = rcws.Use(sections[s]);
                        foreach (var kind in HeaderFooterKinds)
                        {
                            token.ThrowIfCancellationRequested();
                            var header = rcws.Use(section.Headers[kind]);
                            if (header.Exists) ReplaceInShapes(rcws, rcws.Use(header.Shapes), options, rules, ref replaced, token);
                            var footer = rcws.Use(section.Footers[kind]);
                            if (footer.Exists) ReplaceInShapes(rcws, rcws.Use(footer.Shapes), options, rules, ref replaced, token);
                        }
                    }
                }

                if (replaced == 0)
                    return ProcessResult.Ok("未找到匹配内容，文件未改动", context.WorkingPath);

                token.ThrowIfCancellationRequested();
                doc.Save();

                var note = trackRevisions ? "（文档处于修订模式，替换会记录为修订）" : string.Empty;
                var countText = _unknownCount ? "替换完成（部分规则命中次数未能统计）" : $"已替换 {replaced} 处";
                return ProcessResult.Ok(countText + note, context.WorkingPath);
            }
            finally
            {
                try { doc.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                catch (Exception) { /* 引擎可能已经退出或崩溃，宿主会处理 */ }
            }
        }
        catch (COMException ex) when (IsPasswordError(ex))
        {
            return ProcessResult.Fail("文档受密码保护，无法处理");
        }
        catch (COMException ex) when (IsOpenFailure(ex))
        {
            return ProcessResult.Fail("文档无法打开（可能受密码保护或已损坏）");
        }
        finally
        {
            rcws.ReleaseAll();
        }
    }

    private static bool ShouldSearchStory(Word.Range story, ReplaceOptions options)
    {
        Word.WdStoryType type;
        try { type = story.StoryType; }
        catch (COMException) { return true; }
        return type switch
        {
            Word.WdStoryType.wdMainTextStory => options.SearchBody,
            Word.WdStoryType.wdFootnotesStory or Word.WdStoryType.wdEndnotesStory => options.SearchNotes,
            Word.WdStoryType.wdCommentsStory => options.SearchComments,
            Word.WdStoryType.wdTextFrameStory => false,    // 文本框由形状递归处理，避免重复匹配
            Word.WdStoryType.wdEvenPagesHeaderStory or Word.WdStoryType.wdPrimaryHeaderStory
                or Word.WdStoryType.wdEvenPagesFooterStory or Word.WdStoryType.wdPrimaryFooterStory
                or Word.WdStoryType.wdFirstPageHeaderStory or Word.WdStoryType.wdFirstPageFooterStory
                => options.SearchHeadersFooters,
            _ => options.SearchHeadersFooters || options.SearchNotes || options.SearchComments,
        };
    }

    private static int ReplaceIn(ComScope rcws, Word.Range range, ReplaceOptions options, FindRule rule, CancellationToken token)
    {
        // 纯文本规则（无通配符/格式条件）先读一次 story 文本做低成本预检：
        // 绝大多数文档不含待查词，这样可以省掉 ResetFind（约 30 次 COM 属性设置）+ 两次 Find 扫描。
        if (IsPlainTextRule(options, rule))
        {
            string storyText;
            try { storyText = range.Text ?? string.Empty; }
            catch (COMException) { storyText = string.Empty; }
            if (!ContainsLiteral(storyText, rule.Find, options)) return 0;
        }

        // 先只读统计命中次数，再用原有 wdReplaceAll 一次替换：替换行为与旧版完全一致。
        // 探测在通配符/格式条件下也尝试执行；探测失败时仍按原逻辑替换，但报告会说明次数未知。
        var count = CountMatches(rcws, range, options, rule, token);
        // 探测成功且确认 0 命中：不必再做第二遍 Find.Execute（整篇扫描很贵，实测无命中文档每规则省一半时间）。
        if (count == 0) return 0;
        // 确认有命中后才设置 Find（CountMatches 已经用同样的参数探测过），避免零命中时白设两次。
        var find = rcws.Use(range.Find);
        ResetFind(rcws, find, options, rule);
        var replaced = find.Execute(Replace: Word.WdReplace.wdReplaceAll);
        if (!replaced) return 0;
        if (count >= 0) return Math.Max(1, count);
        _unknownCount = true;
        return 1;
    }

    private static bool IsPlainTextRule(ReplaceOptions options, FindRule rule)
        => !options.UseWildcards
           && string.IsNullOrWhiteSpace(options.FormatFontName)
           && options.FormatFontSize <= 0
           && !options.OnlyBold && !options.OnlyItalic
           && string.IsNullOrWhiteSpace(options.FormatStyleName)
           && rule.Find.Length > 0
           && rule.Find.IndexOfAny([' ', '\t', '\u3000', '?', '*', '^', '[', ']', '<', '>', '\\', '#']) < 0;

    private static bool ContainsLiteral(string text, string find, ReplaceOptions options)
        => text.Contains(find, options.MatchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase);

    private static int CountMatches(ComScope rcws, Word.Range range, ReplaceOptions options, FindRule rule, CancellationToken token)
    {
        var count = 0;
        try
        {
            var probe = rcws.Use(range.Duplicate);
            var originalEnd = probe.End;
            var find = rcws.Use(probe.Find);
            ResetFind(rcws, find, options, rule);
            find.Wrap = Word.WdFindWrap.wdFindStop;
            while (probe.Start < originalEnd)
            {
                token.ThrowIfCancellationRequested();
                if (!find.Execute()) break;
                count++;
                var next = probe.End;
                if (next >= originalEnd) break;
                probe.SetRange(next, originalEnd);
                if (count > 1_000_000) return -1;
            }
        }
        catch (COMException)
        {
            // WPS 对部分高级 Find 支持有限：计数失败返回 -1（次数未知），由实际替换决定成败
            return -1;
        }
        return count;
    }

    [ThreadStatic] private static bool _unknownCount;

    /// <summary>引擎会在同一个实例里跨文档保留上一次 Find 的开关，所以每一项都要显式写死。</summary>
    private static void ResetFind(ComScope rcws, Word.Find find, ReplaceOptions options, FindRule rule)
    {
        find.ClearFormatting();
        var replacement = rcws.Use(find.Replacement);
        replacement.ClearFormatting();
        find.Text = rule.Find;
        replacement.Text = rule.Replace;
        find.Forward = true;
        find.Wrap = Word.WdFindWrap.wdFindContinue;     // 保持旧版行为：整个 story 内全部替换
        find.MatchCase = options.MatchCase;
        find.MatchWholeWord = options.MatchWholeWord && !options.UseWildcards;
        find.MatchWildcards = options.UseWildcards;
        find.MatchSoundsLike = false;
        find.MatchAllWordForms = false;
        find.MatchByte = options.MatchByte;
        find.IgnoreSpace = true;
        find.IgnorePunct = false;

        var hasFormat = false;
        var font = rcws.Use(find.Font);
        if (!string.IsNullOrWhiteSpace(options.FormatFontName))
        {
            font.Name = options.FormatFontName.Trim();
            hasFormat = true;
        }
        if (options.FormatFontSize > 0)
        {
            font.Size = (float)options.FormatFontSize;
            hasFormat = true;
        }
        if (options.OnlyBold)
        {
            font.Bold = 1;
            hasFormat = true;
        }
        if (options.OnlyItalic)
        {
            font.Italic = 1;
            hasFormat = true;
        }
        if (!string.IsNullOrWhiteSpace(options.FormatStyleName))
        {
            object style = options.FormatStyleName.Trim();
            find.set_Style(ref style);
            hasFormat = true;
        }
        find.Format = hasFormat;
        // 不写 find.IgnoreKashida：两家对象模型都没有这个成员
    }

    private static void ReplaceInShapes(
        ComScope rcws, Word.Shapes shapes, ReplaceOptions options, IReadOnlyList<FindRule> rules, ref int replaced, CancellationToken token)
    {
        int count;
        try { count = shapes.Count; }
        catch (COMException) { return; }

        for (var i = 1; i <= count; i++)
        {
            token.ThrowIfCancellationRequested();
            try
            {
                object key = i;
                var shape = rcws.Use(shapes.get_Item(ref key));
                ReplaceInShape(rcws, shape, options, rules, ref replaced, token, 0);
            }
            catch (COMException)
            {
                // 没有文字层、或引擎对个别形状不支持：跳过这个形状，不影响其余内容
            }
        }
    }

    private static void ReplaceInShape(
        ComScope rcws, Word.Shape shape, ReplaceOptions options, IReadOnlyList<FindRule> rules, ref int replaced, CancellationToken token, int depth)
    {
        if (depth > MaxShapeDepth) return;

        int type;
        try { type = (int)shape.Type; }
        catch (COMException) { return; }

        if (type == MsoGroup)
        {
            ReplaceInChildren(rcws, shape.GroupItems, options, rules, ref replaced, token, isGroup: true, depth: depth + 1);
            return;
        }
        if (type == MsoCanvas)
        {
            ReplaceInChildren(rcws, shape.CanvasItems, options, rules, ref replaced, token, isGroup: false, depth: depth + 1);
            return;
        }

        Word.TextFrame frame;
        try { frame = rcws.Use(shape.TextFrame); }
        catch (COMException) { return; }
        if (frame.HasText == 0) return;

        var textRange = rcws.Use(frame.TextRange);
        if (rules.Any(rule => IsPlainTextRule(options, rule)))
        {
            string shapeText;
            try { shapeText = textRange.Text ?? string.Empty; }
            catch (COMException) { shapeText = string.Empty; }
            var plainRules = rules.Where(rule => IsPlainTextRule(options, rule))
                .Where(rule => ContainsLiteral(shapeText, rule.Find, options)).ToList();
            if (plainRules.Count == 0) return;
            rules = plainRules;
        }
        foreach (var rule in rules)
        {
            token.ThrowIfCancellationRequested();
            replaced += ReplaceIn(rcws, textRange, options, rule, token);
        }
    }

    private static void ReplaceInChildren(
        ComScope rcws, object childrenObject, ReplaceOptions options, IReadOnlyList<FindRule> rules, ref int replaced, CancellationToken token, bool isGroup, int depth)
    {
        if (isGroup)
        {
            var children = rcws.Use((Word.GroupShapes)childrenObject);
            for (var i = 1; i <= children.Count; i++)
            {
                token.ThrowIfCancellationRequested();
                try
                {
                    object key = i;
                    ReplaceInShape(rcws, rcws.Use(children.get_Item(ref key)), options, rules, ref replaced, token, depth);
                }
                catch (COMException) { }
            }
        }
        else
        {
            var children = rcws.Use((Word.CanvasShapes)childrenObject);
            for (var i = 1; i <= children.Count; i++)
            {
                token.ThrowIfCancellationRequested();
                try
                {
                    object key = i;
                    ReplaceInShape(rcws, rcws.Use(children.get_Item(ref key)), options, rules, ref replaced, token, depth);
                }
                catch (COMException) { }
            }
        }
    }

    private static bool IsPasswordError(COMException ex)
        => ex.HResult == unchecked((int)0x800A1520)
           || ex.HResult == 5408
           || ex.Message.Contains("密码", StringComparison.Ordinal)
           || ex.Message.Contains("password", StringComparison.OrdinalIgnoreCase);

    private static bool IsOpenFailure(COMException ex)
        => ex.HResult == unchecked((int)0x80004004)
           || ex.Message.Contains("文档打开失败", StringComparison.Ordinal);
}
