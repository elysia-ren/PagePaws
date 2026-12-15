using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocBatchMaster.Core;
using DocBatchMaster.Core.Files;

namespace DocBatchMaster.Engines.Processors.OpenXml;

/// <summary>按操作指定需要校验的部件，避免整包校验误杀 WPS 历史文档。</summary>
[Flags]
internal enum OpenXmlValidationScope
{
    None = 0,
    MainDocument = 1,
    CoreProperties = 2,
    ExtendedProperties = 4,
    CustomProperties = 8,
}

/// <summary>
/// OpenXML 路线（路线 3）的公共外壳：文件头预检、在临时副本上编辑、按操作校验、原子替换。
/// 只接受未加密的 .docx；加密/旧格式由调用方转用文档引擎步骤。
/// 原文件（流水线中的工作副本）在成功替换前始终不被改写。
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

    /// <summary>兼容旧调用：默认只校验正文主部件。</summary>
    public static ProcessResult Edit(
        string path,
        Func<WordprocessingDocument, (ProcessResult Result, bool Modified)> body,
        CancellationToken token)
    {
        return Edit(path, body, OpenXmlValidationScope.MainDocument, token, afterTempSaved: null);
    }

    public static ProcessResult Edit(
        string path,
        Func<WordprocessingDocument, (ProcessResult Result, bool Modified)> body,
        OpenXmlValidationScope validationScope,
        CancellationToken token)
    {
        return Edit(path, body, validationScope, token, afterTempSaved: null);
    }

    /// <summary>
    /// 事务式编辑：原文件 → 同目录临时文件 → 在临时文件上编辑并校验 → 保存 →
    /// 同卷 File.Replace 原子替换。任何一步失败都删除临时文件，原工作副本保持不变。
    /// afterTempSaved 仅供测试模拟保存后的提交失败，生产调用传 null。
    /// </summary>
    internal static ProcessResult Edit(
        string path,
        Func<WordprocessingDocument, (ProcessResult Result, bool Modified)> body,
        OpenXmlValidationScope validationScope,
        CancellationToken token,
        Action<string>? afterTempSaved)
    {
        if (Preflight(path) is { } problem) return problem;

        var fullPath = Path.GetFullPath(path);
        var directory = Path.GetDirectoryName(fullPath)!;
        var tempPath = Path.Combine(directory, "." + Path.GetFileName(fullPath) + "." + Guid.NewGuid().ToString("N") + ".tmp");
        var committed = false;
        try
        {
            File.Copy(fullPath, tempPath, overwrite: false);

            ProcessResult result;
            using (var document = WordprocessingDocument.Open(
                       tempPath,
                       isEditable: true,
                       new OpenSettings { AutoSave = false }))
            {
                token.ThrowIfCancellationRequested();
                var (bodyResult, modified) = body(document);
                result = bodyResult;
                if (!result.IsSuccess || !modified) return result;

                token.ThrowIfCancellationRequested();
                if (ValidateScope(document, validationScope, token) is { } validationProblem)
                    return ProcessResult.Fail(validationProblem);

                SaveRootElements(document);
                token.ThrowIfCancellationRequested();
                document.Save();
            }

            token.ThrowIfCancellationRequested();
            afterTempSaved?.Invoke(tempPath);

            if (ValidateSavedPackage(tempPath, validationScope, token) is { } packageProblem)
                return ProcessResult.Fail(packageProblem);

            token.ThrowIfCancellationRequested();
            try
            {
                // 同目录、同卷；禁止 File.Replace 失败后悄悄退化成普通复制覆盖。
                File.Replace(tempPath, fullPath, destinationBackupFileName: null);
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or PlatformNotSupportedException or NotSupportedException)
            {
                return ProcessResult.Fail($"保存后的原子替换失败，原文件保持不变：{ex.Message}");
            }

            committed = true;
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
        catch (IOException ex)
        {
            return ProcessResult.Fail($"OpenXML 处理失败，原文件保持不变：{ex.Message}");
        }
        catch (UnauthorizedAccessException ex)
        {
            return ProcessResult.Fail($"文件没有读写权限：{ex.Message}");
        }
        finally
        {
            if (!committed) TryDelete(tempPath);
        }
    }

    /// <summary>只读访问：提取图片等只读操作不进入保存/校验流程。</summary>
    public static ProcessResult Read(
        string path,
        Func<WordprocessingDocument, ProcessResult> body,
        CancellationToken token)
    {
        if (Preflight(path) is { } problem) return problem;

        try
        {
            using var document = WordprocessingDocument.Open(path, false, new OpenSettings { AutoSave = false });
            token.ThrowIfCancellationRequested();
            return body(document);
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

    private static string? ValidateScope(WordprocessingDocument document, OpenXmlValidationScope scope, CancellationToken token)
    {
        var validator = new OpenXmlValidator(FileFormatVersions.Office2019);
        var errors = new List<ValidationErrorInfo>();

        if ((scope & OpenXmlValidationScope.MainDocument) != 0)
        {
            var mainDocument = document.MainDocumentPart?.Document;
            if (mainDocument is null) return "文档缺少正文主部件";
            errors.AddRange(validator.Validate(mainDocument, token));
        }
        if ((scope & OpenXmlValidationScope.CoreProperties) != 0 && document.CoreFilePropertiesPart is { } core)
            errors.AddRange(validator.Validate(core, token));
        if ((scope & OpenXmlValidationScope.ExtendedProperties) != 0 && document.ExtendedFilePropertiesPart is { } extended)
            errors.AddRange(validator.Validate(extended, token));
        if ((scope & OpenXmlValidationScope.CustomProperties) != 0 && document.CustomFilePropertiesPart is { } custom)
            errors.AddRange(validator.Validate(custom, token));

        if (errors.Count == 0) return null;
        var detail = string.Join("；", errors.Take(5).Select(e =>
            $"{(e.Part is null ? string.Empty : e.Part.Uri + "：")}{e.Description}"));
        return "生成的文档未通过 OpenXML 校验：" + detail;
    }

    private static string? ValidateSavedPackage(string tempPath, OpenXmlValidationScope scope, CancellationToken token)
    {
        try
        {
            using var document = WordprocessingDocument.Open(tempPath, false, new OpenSettings { AutoSave = false });
            token.ThrowIfCancellationRequested();

            // 自定义属性是整部件删除；保存后重新打开必须确认部件及其包关系已经消失。
            if ((scope & OpenXmlValidationScope.CustomProperties) != 0 && document.CustomFilePropertiesPart is not null)
                return "保存后的文档结构校验失败：自定义属性部件未能完全删除";

            return ValidateScope(document, scope, token);
        }
        catch (OperationCanceledException)
        {
            throw;
        }
        catch (Exception ex) when (ex is OpenXmlPackageException or FileFormatException or InvalidDataException or IOException or UnauthorizedAccessException)
        {
            return "保存后的文档结构校验失败，原文件保持不变：" + ex.Message;
        }
    }

    private static void SaveRootElements(WordprocessingDocument document)
    {
        document.MainDocumentPart?.Document?.Save();
        document.ExtendedFilePropertiesPart?.Properties?.Save();
        document.CustomFilePropertiesPart?.Properties?.Save();
    }

    private static void TryDelete(string path)
    {
        try
        {
            if (File.Exists(path)) File.Delete(path);
        }
        catch
        {
            // 清理临时文件失败不应掩盖真正的处理结果
        }
    }
}
