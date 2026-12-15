using System.Runtime.InteropServices;
using DocBatchMaster.Core;
using DocBatchMaster.Core.Interfaces;
using DocBatchMaster.Engines.Com;

namespace DocBatchMaster.Engines.Processors.DocEngine;

/// <summary>批量转 PDF 的参数。没有可选项，但仍是独立类型，界面按类型给它一个空模板。</summary>
public sealed class ToPdfOptions;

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
        if (EngineFilePreflight.Check(context.WorkingPath) is { } problem)
            return Task.FromResult(problem);

        return host.RunAsync((handle, _) => Export(handle, context), token);
    }

    private static ProcessResult Export(EngineHandle handle, FileContext context)
    {
        var pdfPath = Path.ChangeExtension(context.WorkingPath, ".pdf");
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
                if (File.Exists(pdfPath)) File.Delete(pdfPath);

                doc.ExportAsFixedFormat(
                    OutputFileName: pdfPath,
                    ExportFormat: Word.WdExportFormat.wdExportFormatPDF,
                    OpenAfterExport: false,
                    OptimizeFor: Word.WdExportOptimizeFor.wdExportOptimizeForPrint,
                    Range: Word.WdExportRange.wdExportAllDocument,
                    Item: Word.WdExportItem.wdExportDocumentContent,
                    IncludeDocProps: false,
                    KeepIRM: true,
                    CreateBookmarks: Word.WdExportCreateBookmarks.wdExportCreateNoBookmarks,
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
                : ProcessResult.Fail("引擎报告成功，但没有生成 PDF");
        }
        catch (COMException ex) when (IsPasswordError(ex))
        {
            return ProcessResult.Fail("文档受密码保护，无法转换");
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

    private static bool IsPasswordError(COMException ex)
        => ex.HResult == unchecked((int)0x800A1520)
           || ex.HResult == 5408
           || ex.Message.Contains("密码", StringComparison.Ordinal)
           || ex.Message.Contains("password", StringComparison.OrdinalIgnoreCase);

    private static bool IsOpenFailure(COMException ex)
        => ex.HResult == unchecked((int)0x80004004)
           || ex.Message.Contains("文档打开失败", StringComparison.Ordinal);
}
