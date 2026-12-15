using DocBatchMaster.Core;
using DocBatchMaster.Core.Interfaces;
using DocBatchMaster.Engines.Com;
using DocBatchMaster.Engines.Processors.Formatting;

namespace DocBatchMaster.Engines.Processors.DocEngine;

public sealed class SaveAsDocxOptions;

/// <summary>
/// 用文档引擎把旧格式（.doc / .rtf / .docm）另存为 .docx，供后面的 OpenXML 步骤处理。
/// 已经是 .docx 的文件直接跳过。
/// </summary>
public sealed class WordSaveAsDocxProcessor(WordComHost host) : FileProcessorBase<SaveAsDocxOptions>
{
    public override string Id => "word.save_as_docx";

    public override string Name => "另存为 .docx";

    public override string Category => "Word 处理";

    public override string Description => "用文档引擎把 .doc/.rtf 转成 .docx（已是 .docx 的跳过），供后续 OpenXML 步骤使用";

    public override IReadOnlySet<string> SupportedExtensions => WordFormattingRunner.WordDocumentExtensions;

    protected override Task<ProcessResult> ExecuteAsync(SaveAsDocxOptions options, FileContext context, CancellationToken token)
    {
        if (string.Equals(Path.GetExtension(context.WorkingPath), ".docx", StringComparison.OrdinalIgnoreCase))
            return Task.FromResult(ProcessResult.Skip("已经是 .docx，无需转换"));

        return WordFormattingRunner.RunAsync(host, context, token, (_, doc, _, _) =>
        {
            var target = UniqueDocxPath(context.WorkingPath);
            doc.SaveAs2(target, Word.WdSaveFormat.wdFormatXMLDocument);
            return File.Exists(target)
                ? ProcessResult.Ok("已另存为 .docx", target)
                : ProcessResult.Fail("引擎报告成功，但没有生成 .docx 文件");
        });
    }

    private static string UniqueDocxPath(string workingPath)
    {
        var directory = Path.GetDirectoryName(workingPath)!;
        var stem = Path.GetFileNameWithoutExtension(workingPath);
        var candidate = Path.Combine(directory, stem + ".docx");
        for (var n = 2; File.Exists(candidate); n++)
            candidate = Path.Combine(directory, $"{stem}_{n}.docx");
        return candidate;
    }
}
