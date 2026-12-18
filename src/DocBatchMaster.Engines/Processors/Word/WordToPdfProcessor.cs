using System.Runtime.InteropServices;
using DocBatchMaster.Core;
using DocBatchMaster.Core.Files;
using DocBatchMaster.Core.Interfaces;
using DocBatchMaster.Engines.Com;

namespace DocBatchMaster.Engines.Processors.DocEngine;

/// <summary>批量转 PDF 的参数。没有可选项，但仍是独立类型，界面按类型给它一个空模板。</summary>
public sealed class ToPdfOptions
{
    public static IReadOnlyList<string> BookmarkLabels { get; } = ["无", "标题", "Word书签"];
    public static IReadOnlyList<string> OptimizeLabels { get; } = ["打印", "屏幕"];

    /// <summary>导出页面范围：0=全部，1=起始页到结束页（1 起）。</summary>
    public string PageRange { get; set; } = "全部";

    /// <summary>导出时是否包含批注/修订标记（默认否，保持旧版打印版行为）。</summary>
    public bool IncludeMarkup { get; set; }

    /// <summary>是否包含文档属性（标题/作者等元数据）。</summary>
    public bool IncludeDocProperties { get; set; }

    /// <summary>PDF 书签：无/标题/Word 书签。</summary>
    public string Bookmarks { get; set; } = "无";

    /// <summary>优化目标：打印/屏幕。</summary>
    public string OptimizeFor { get; set; } = "打印";
}

/// <summary>把 Word 文档导出为 PDF（只输出正文内容，不含批注和修订标记）。</summary>
public sealed class WordToPdfProcessor(WordComHost host) : FileProcessorBase<ToPdfOptions>
{
    private const string SentinelPassword = "dbm-no-prompt";

    public override string Id => "word.to_pdf";

    public override string Name => "批量转 PDF";

    public override string Category => "Word 处理";

    public override string Description => "输出不含批注和修订标记的打印版 PDF（与文档同名）";

    public override IReadOnlySet<string> SupportedExtensions { get; } =
        new HashSet<string>(StringComparer.OrdinalIgnoreCase) { ".doc", ".docx", ".docm", ".rtf" };

    protected override Task<ProcessResult> ExecuteAsync(ToPdfOptions options, FileContext context, CancellationToken token)
    {
        if (!TryParseRange(options.PageRange, out var fromPage, out var toPage, out var rangeError))
            return Task.FromResult(ProcessResult.Fail(rangeError));
        if (options.Bookmarks?.Trim() is not (null or "" or "无" or "标题" or "Heading" or "headings" or "Word书签" or "Word 书签" or "Word" or "word"))
            return Task.FromResult(ProcessResult.Fail("PDF 书签应为“无”“标题”或“Word书签”"));
        if (options.OptimizeFor?.Trim() is not (null or "" or "打印" or "屏幕" or "Screen" or "screen"))
            return Task.FromResult(ProcessResult.Fail("PDF 优化目标应为“打印”或“屏幕”"));
        if (EngineFilePreflight.Check(context.WorkingPath) is { } problem)
            return Task.FromResult(problem);

        return host.RunAsync((handle, _) => Export(handle, options, fromPage, toPage, context), token);
    }

    private static bool TryParseRange(string? text, out int from, out int to, out string error)
    {
        from = 0;
        to = 0;
        error = string.Empty;
        if (string.IsNullOrWhiteSpace(text) || text.Trim() is "全部" or "所有" or "all")
            return true;
        var parts = text.Trim().Replace('～', '-').Replace('—', '-').Split('-', 2, StringSplitOptions.TrimEntries);
        if (parts.Length == 1 && int.TryParse(parts[0], out var single) && single > 0)
        {
            from = to = single;
            return true;
        }
        if (parts.Length == 2 && int.TryParse(parts[0], out var start) && int.TryParse(parts[1], out var end)
            && start > 0 && end >= start)
        {
            from = start;
            to = end;
            return true;
        }
        error = "PDF 页面范围格式应为“全部”、单页如“3”，或区间如“2-5”";
        return false;
    }

    private static ProcessResult Export(EngineHandle handle, ToPdfOptions options, int fromPage, int toPage, FileContext context)
    {
        // 高负载并发下 Word 导出 PDF 偶尔会瞬时失败（实测约 0.5%，同一文件单独重跑必成功）。
        // 最多尝试 3 次；密码/打开失败等确定性错误不重试，半成品 PDF 在重试前会清掉。
        const int maxAttempts = 3;
        // 路径只算一次：否则第一次失败留下的半成品会让下一次改用 _2.pdf 之类的新名字，半成品永远留在输出目录。
        var pdfPath = PathNormalizer.UniquePath(Path.ChangeExtension(context.WorkingPath, ".pdf"));
        ProcessResult? last = null;
        for (var attempt = 1; attempt <= maxAttempts; attempt++)
        {
            last = ExportOnce(handle, options, fromPage, toPage, context, pdfPath);
            if (last.IsSuccess || !last.Retryable) return last;
            try { if (File.Exists(pdfPath)) File.Delete(pdfPath); }
            catch (IOException) { /* 下次导出会覆盖；删不掉不影响重试 */ }
            Thread.Sleep(TimeSpan.FromMilliseconds(300 * attempt));
        }
        return last!;
    }

    private static ProcessResult ExportOnce(
        EngineHandle handle, ToPdfOptions options, int fromPage, int toPage, FileContext context, string pdfPath)
    {
        var rcws = new ComScope();
        try
        {
            var app = handle.App;
            var docs = rcws.Use(app.Documents);
            // 同样不能传 Visible:false（见 docs/引擎兼容性记录.md 第三节）
            var doc = rcws.Use(docs.Open(
                context.WorkingPath,
                ConfirmConversions: false,
                ReadOnly: true,
                AddToRecentFiles: false,
                PasswordDocument: SentinelPassword,
                NoEncodingDialog: true));
            try
            {
                var exportRange = fromPage > 0
                    ? Word.WdExportRange.wdExportFromTo
                    : Word.WdExportRange.wdExportAllDocument;
                var bookmarks = options.Bookmarks?.Trim() switch
                {
                    "标题" or "Heading" or "headings" => Word.WdExportCreateBookmarks.wdExportCreateHeadingBookmarks,
                    "Word书签" or "Word 书签" or "Word" or "word" => Word.WdExportCreateBookmarks.wdExportCreateWordBookmarks,
                    _ => Word.WdExportCreateBookmarks.wdExportCreateNoBookmarks,
                };
                var optimize = options.OptimizeFor?.Trim() switch
                {
                    "屏幕" or "Screen" or "screen" => Word.WdExportOptimizeFor.wdExportOptimizeForOnScreen,
                    _ => Word.WdExportOptimizeFor.wdExportOptimizeForPrint,
                };
                doc.ExportAsFixedFormat(
                    OutputFileName: pdfPath,
                    ExportFormat: Word.WdExportFormat.wdExportFormatPDF,
                    OpenAfterExport: false,
                    OptimizeFor: optimize,
                    Range: exportRange,
                    From: fromPage,
                    To: toPage,
                    Item: options.IncludeMarkup ? Word.WdExportItem.wdExportDocumentWithMarkup : Word.WdExportItem.wdExportDocumentContent,
                    IncludeDocProps: options.IncludeDocProperties,
                    KeepIRM: true,
                    CreateBookmarks: bookmarks,
                    DocStructureTags: true,
                    BitmapMissingFonts: true,
                    UseISO19005_1: false);
            }
            finally
            {
                try { doc.Close(Word.WdSaveOptions.wdDoNotSaveChanges); }
                catch (Exception) { /* 引擎可能已经退出或崩溃，宿主会处理 */ }
            }

            return File.Exists(pdfPath)
                ? ProcessResult.Ok("已导出 PDF", pdfPath)
                : ProcessResult.Fail("引擎报告成功，但没有生成 PDF", retryable: true);
        }
        catch (COMException ex) when (IsPasswordError(ex))
        {
            return ProcessResult.Fail("文档受密码保护，无法转换");
        }
        catch (COMException ex) when (IsOpenFailure(ex))
        {
            return ProcessResult.Fail("文档无法打开（可能受密码保护或已损坏）");
        }
        catch (COMException ex)
        {
            // RPC 断连类错误说明引擎实例可能已经失效：直接抛给 WordComHost，由它回收引擎并让下一个文件用新实例，
            // 不在同一个失效的 handle.App 上重试。
            if (IsEngineConnectionLost(ex)) throw;
            // 其余导出失败视为瞬时故障，带上 HRESULT 供诊断，并按 Retryable 决定是否重试。
            var retryable = IsTransientExportFailure(ex);
            return ProcessResult.Fail($"导出 PDF 失败（0x{ex.HResult:X8}）：{ex.Message}", retryable);
        }
        finally
        {
            rcws.ReleaseAll();
        }
    }

    /// <summary>引擎/RPC 连接已断开：应当让宿主回收引擎，而不是在同一实例上重试。</summary>
    private static bool IsEngineConnectionLost(COMException ex)
    {
        return ex.HResult is unchecked((int)0x800706BA)     // RPC_S_SERVER_UNAVAILABLE
            or unchecked((int)0x800706BE)                    // RPC_S_CALL_FAILED
            or unchecked((int)0x800706BF)                    // RPC_S_CALL_FAILED_DNE
            or unchecked((int)0x80010108)                    // RPC_E_DISCONNECTED
            or unchecked((int)0x800401FD)                    // CO_E_OBJECTNOTCONNECTED
            or unchecked((int)0x80080005);                   // CO_E_SERVER_EXEC_FAILURE
    }

    /// <summary>
    /// 是否属于可重试的瞬时导出失败：仅在引擎实例仍然健康、只是导出命令偶发失败时重试。
    /// 连接断开类错误（见 <see cref="IsEngineConnectionLost"/>）不在此列；E_FAIL 过于宽泛，也不当作瞬时故障。
    /// </summary>
    private static bool IsTransientExportFailure(COMException ex)
    {
        return ex.HResult is unchecked((int)0x800A1600)     // Word：导出失败/命令不可用
            or unchecked((int)0x800A1066);                   // Word：命令失败（导出时偶发）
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
