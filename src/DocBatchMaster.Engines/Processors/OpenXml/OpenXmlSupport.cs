using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocBatchMaster.Core;
using DocBatchMaster.Core.Files;

namespace DocBatchMaster.Engines.Processors.OpenXml;

/// <summary>
/// OpenXML 路线（路线 3）的公共外壳：文件头预检、打开 .docx、保存前 OpenXmlValidator 校验、保存。
/// 只接受未加密的 .docx；加密/旧格式由调用方转用文档引擎步骤。
/// </summary>
internal static class OpenXmlSupport
{
    public static ProcessResult? Preflight(string path)
    {
        return FileInspector.Inspect(path) switch
        {
            FileHealth.Ok => null,
            FileHealth.LegacyOrProtected => ProcessResult.Fail(
                "文档可能受密码保护，或实际是旧格式（如 .doc）；请先使用文档引擎步骤（如「另存为 .docx」）处理"),
            FileHealth.WrongExtension => ProcessResult.Fail("文件后缀与实际格式不符（或为空文件），无法处理"),
            FileHealth.Corrupt => ProcessResult.Fail("文件已损坏（OOXML 容器不完整），无法处理"),
            FileHealth.Unreadable => ProcessResult.Fail("文件无法读取或被占用"),
            _ => ProcessResult.Fail("文件检查未通过，无法处理"),
        };
    }

    /// <summary>
    /// body 返回 (结果, 是否修改了文档)。只有修改成功且 OpenXmlValidator 校验通过才写回文件。
    /// </summary>
    public static ProcessResult Edit(
        string path,
        Func<WordprocessingDocument, (ProcessResult Result, bool Modified)> body,
        CancellationToken token)
    {
        if (Preflight(path) is { } problem) return problem;

        try
        {
            // 关键：关闭 AutoSave。OpenXML SDK 默认 AutoSave=true，即使这里校验失败或
            // 取消/异常提前退出，document 释放时也会把内存里的修改写回文件，破坏“失败即回滚”。
            var openSettings = new OpenSettings { AutoSave = false };
            using var document = WordprocessingDocument.Open(path, isEditable: true, openSettings);
            token.ThrowIfCancellationRequested();
            var (result, modified) = body(document);
            if (!result.IsSuccess || !modified) return result;

            token.ThrowIfCancellationRequested();
            // 只校验本次会改写的正文主部件：个别引擎（实测 WPS 另存的 .docx）生成的 styles.xml
            // 本身就不符合架构，整包校验会误杀本来能正常改写/打开的文档。
            var mainDocument = document.MainDocumentPart?.Document;
            var errors = mainDocument is null
                ? new List<ValidationErrorInfo>()
                : new OpenXmlValidator(FileFormatVersions.Office2019).Validate(mainDocument).Take(5).ToList();
            if (errors.Count > 0)
            {
                var detail = string.Join("；", errors.Select(e =>
                    $"{(e.Part is null ? string.Empty : e.Part.Uri + "：")}{e.Description}"));
                return ProcessResult.Fail("生成的文档未通过 OpenXML 校验：" + detail);
            }

            // 修改的是 DOM，需要先把各部件根元素写回部件流，再保存整个包
            document.MainDocumentPart?.Document?.Save();
            document.ExtendedFilePropertiesPart?.Properties?.Save();
            document.Save();
            return result;
        }
        catch (OperationCanceledException)
        {
            throw;
        }
        catch (OpenXmlPackageException ex)
        {
            return ProcessResult.Fail($"无法打开 OOXML 文档：{ex.Message}");
        }
        catch (FileFormatException ex)
        {
            return ProcessResult.Fail($"文件格式错误：{ex.Message}");
        }
        catch (InvalidDataException ex)
        {
            return ProcessResult.Fail($"文件已损坏：{ex.Message}");
        }
        catch (IOException)
        {
            return ProcessResult.Fail("文件无法读取或被占用");
        }
        catch (UnauthorizedAccessException)
        {
            return ProcessResult.Fail("文件没有读写权限");
        }
    }
}
