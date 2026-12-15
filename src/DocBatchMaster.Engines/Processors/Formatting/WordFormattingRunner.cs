using System.Runtime.InteropServices;
using DocBatchMaster.Core;
using DocBatchMaster.Engines.Com;
using DocBatchMaster.Engines.Processors.DocEngine;

namespace DocBatchMaster.Engines.Processors.Formatting;

/// <summary>
/// 排版清洗类处理器的公共外壳：预检、打开文档（哨兵密码、不传 Visible:false）、
/// 保存/关闭、密码与打开失败映射。只有真正改了内容才保存。
/// </summary>
internal static class WordFormattingRunner
{
    private const string SentinelPassword = "dbm-no-prompt";

    public static IReadOnlySet<string> WordDocumentExtensions { get; } =
        new HashSet<string>(StringComparer.OrdinalIgnoreCase) { ".doc", ".docx", ".docm", ".rtf" };

    public static Task<ProcessResult> RunAsync(
        WordComHost host,
        FileContext context,
        CancellationToken token,
        Func<Word.Application, Word.Document, ComScope, CancellationToken, ProcessResult> body)
    {
        if (EngineFilePreflight.Check(context.WorkingPath) is { } problem)
            return Task.FromResult(problem);

        return host.RunAsync((handle, t) => Execute(handle.App, context, body, t), token);
    }

    private static ProcessResult Execute(
        Word.Application app,
        FileContext context,
        Func<Word.Application, Word.Document, ComScope, CancellationToken, ProcessResult> body,
        CancellationToken token)
    {
        var rcws = new ComScope();
        try
        {
            var docs = rcws.Use(app.Documents);
            var doc = rcws.Use(docs.Open(
                context.WorkingPath,
                ConfirmConversions: false,
                ReadOnly: false,
                AddToRecentFiles: false,
                PasswordDocument: SentinelPassword,
                NoEncodingDialog: true));
            try
            {
                return body(app, doc, rcws, token);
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

    public static bool ReadTrackRevisions(Word.Document doc)
    {
        try { return doc.TrackRevisions; }
        catch (COMException) { return false; }
    }

    public static ProcessResult Finish(
        Word.Document doc,
        bool changed,
        string changedMessage,
        string unchangedMessage,
        FileContext context,
        bool trackRevisions)
    {
        if (!changed) return ProcessResult.Ok(unchangedMessage, context.WorkingPath);

        doc.Save();
        var note = trackRevisions ? "（文档处于修订模式，改动会记录为修订）" : string.Empty;
        return ProcessResult.Ok(changedMessage + note, context.WorkingPath);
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
