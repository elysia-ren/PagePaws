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
        if (string.IsNullOrEmpty(options.FindText))
            return Task.FromResult(ProcessResult.Fail("查找内容不能为空"));

        if (EngineFilePreflight.Check(context.WorkingPath) is { } problem)
            return Task.FromResult(problem);

        return host.RunAsync((handle, t) => ReplaceAll(handle, options, context, t), token);
    }

    private static ProcessResult ReplaceAll(EngineHandle handle, ReplaceOptions options, FileContext context, CancellationToken token)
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

                var hit = false;

                // 1) 所有文字故事：正文、脚注、尾注、批注、页眉页脚、文本框（用 foreach + NextStoryRange 串联）
                var stories = rcws.Use(doc.StoryRanges);
                foreach (var story in rcws.Enumerate<Word.Range>(stories))
                {
                    token.ThrowIfCancellationRequested();
                    var current = rcws.Use(story);
                    while (current is not null)
                    {
                        token.ThrowIfCancellationRequested();
                        hit |= ReplaceIn(rcws, current, options);
                        current = rcws.UseOrNull(current.NextStoryRange);
                    }
                }

                // 2) 形状里的文字：正文里的，以及每一节每一类页眉页脚里的（StoryRanges 不保证覆盖到）
                ReplaceInShapes(rcws, rcws.Use(doc.Shapes), options, ref hit, token);

                var sections = rcws.Use(doc.Sections);
                for (var s = 1; s <= sections.Count; s++)
                {
                    token.ThrowIfCancellationRequested();
                    var section = rcws.Use(sections[s]);
                    foreach (var kind in HeaderFooterKinds)
                    {
                        token.ThrowIfCancellationRequested();
                        var header = rcws.Use(section.Headers[kind]);
                        if (header.Exists) ReplaceInShapes(rcws, rcws.Use(header.Shapes), options, ref hit, token);
                        var footer = rcws.Use(section.Footers[kind]);
                        if (footer.Exists) ReplaceInShapes(rcws, rcws.Use(footer.Shapes), options, ref hit, token);
                    }
                }

                if (!hit)
                    return ProcessResult.Ok("未找到匹配内容，文件未改动", context.WorkingPath);

                token.ThrowIfCancellationRequested();
                doc.Save();

                var note = trackRevisions ? "（文档处于修订模式，替换会记录为修订）" : string.Empty;
                return ProcessResult.Ok("已替换" + note, context.WorkingPath);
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

    private static bool ReplaceIn(ComScope rcws, Word.Range range, ReplaceOptions options)
    {
        var find = rcws.Use(range.Find);
        ResetFind(rcws, find, options);
        return find.Execute(Replace: Word.WdReplace.wdReplaceAll);
    }

    /// <summary>引擎会在同一个实例里跨文档保留上一次 Find 的开关，所以每一项都要显式写死。</summary>
    private static void ResetFind(ComScope rcws, Word.Find find, ReplaceOptions options)
    {
        find.ClearFormatting();
        var replacement = rcws.Use(find.Replacement);
        replacement.ClearFormatting();
        find.Text = options.FindText;
        replacement.Text = options.ReplaceText;
        find.Forward = true;
        find.Wrap = Word.WdFindWrap.wdFindContinue;     // 没有 wdFindFindAll，这个枚举只有 Stop/Continue/Ask
        find.Format = false;
        find.MatchCase = options.MatchCase;
        find.MatchWholeWord = options.MatchWholeWord;
        find.MatchWildcards = false;
        find.MatchSoundsLike = false;
        find.MatchAllWordForms = false;
        find.MatchByte = true;                          // 区分全角/半角：找到什么就换什么
        find.IgnoreSpace = true;
        find.IgnorePunct = false;
        // 不写 find.IgnoreKashida：两家对象模型都没有这个成员
    }

    private static void ReplaceInShapes(
        ComScope rcws, Word.Shapes shapes, ReplaceOptions options, ref bool hit, CancellationToken token)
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
                ReplaceInShape(rcws, shape, options, ref hit, token, 0);
            }
            catch (COMException)
            {
                // 没有文字层、或引擎对个别形状不支持：跳过这个形状，不影响其余内容
            }
        }
    }

    private static void ReplaceInShape(
        ComScope rcws, Word.Shape shape, ReplaceOptions options, ref bool hit, CancellationToken token, int depth)
    {
        if (depth > MaxShapeDepth) return;

        int type;
        try { type = (int)shape.Type; }
        catch (COMException) { return; }

        if (type == MsoGroup)
        {
            ReplaceInChildren(rcws, shape.GroupItems, options, ref hit, token, isGroup: true, depth: depth + 1);
            return;
        }
        if (type == MsoCanvas)
        {
            ReplaceInChildren(rcws, shape.CanvasItems, options, ref hit, token, isGroup: false, depth: depth + 1);
            return;
        }

        Word.TextFrame frame;
        try { frame = rcws.Use(shape.TextFrame); }
        catch (COMException) { return; }
        if (frame.HasText == 0) return;

        var textRange = rcws.Use(frame.TextRange);
        hit |= ReplaceIn(rcws, textRange, options);
    }

    private static void ReplaceInChildren(
        ComScope rcws, object childrenObject, ReplaceOptions options, ref bool hit, CancellationToken token, bool isGroup, int depth)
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
                    ReplaceInShape(rcws, rcws.Use(children.get_Item(ref key)), options, ref hit, token, depth);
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
                    ReplaceInShape(rcws, rcws.Use(children.get_Item(ref key)), options, ref hit, token, depth);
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
