using DocumentFormat.OpenXml;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Validation;
using DocBatchMaster.Core;
using DocBatchMaster.Core.Files;
using Serilog;

namespace DocBatchMaster.Engines.Processors.OpenXml;

/// <summary>
/// 操作范围标记。整包校验以“编辑前后错误差异”为主；这里保留操作类型，
/// 用于按范围保存根元素、自定义属性整部件删除后的结构检查及诊断。
/// </summary>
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
/// OpenXML 路线（路线 3）的公共外壳：文件头预检、在临时副本上编辑、整包错误差异校验、原子替换。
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

    /// <summary>兼容旧调用：按正文编辑处理（保存正文根元素并做整包错误差异校验）。</summary>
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
    /// 事务式编辑：原文件 → 同目录临时文件 → 在临时文件上编辑 →
    /// 整包错误差异校验 → 保存 → 同卷 File.Replace 原子替换。
    /// 历史校验错误保留并记日志，只拦截编辑后新增的错误。
    /// 任何一步失败都删除临时文件，原工作副本保持不变。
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
        // 先留一份与临时文件完全相同的编辑前快照；只有确实修改时才对它做整包校验，
        // 这样“未命中内容”的 OpenXML 步骤不会平白承担一次全包校验，也不依赖原路径后续是否被外部改动。
        var baselinePath = Path.Combine(directory, "." + Path.GetFileName(fullPath) + "." + Guid.NewGuid().ToString("N") + ".baseline.tmp");
        var committed = false;
        try
        {
            File.Copy(fullPath, tempPath, overwrite: false);
            // 只读源文件复制出的临时副本也会只读；临时文件必须可写才能编辑和清理。
            var tempAttributes = File.GetAttributes(tempPath);
            if ((tempAttributes & FileAttributes.ReadOnly) != 0)
                File.SetAttributes(tempPath, tempAttributes & ~FileAttributes.ReadOnly);
            File.Copy(tempPath, baselinePath, overwrite: false);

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
                SaveRootElements(document, validationScope);
                token.ThrowIfCancellationRequested();
                document.Save();
            }

            token.ThrowIfCancellationRequested();
            var baselineErrors = CapturePackageErrors(baselinePath, token);
            afterTempSaved?.Invoke(tempPath);

            if (ValidateSavedPackage(tempPath, validationScope, baselineErrors, token) is { } packageProblem)
                return ProcessResult.Fail(packageProblem);

            token.ThrowIfCancellationRequested();
            FlushFileToDisk(tempPath);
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
            TryDelete(baselinePath);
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

    private static List<ValidationErrorSnapshot> CapturePackageErrors(string path, CancellationToken token)
    {
        using var document = WordprocessingDocument.Open(path, false, new OpenSettings { AutoSave = false });
        token.ThrowIfCancellationRequested();
        return new OpenXmlValidator(FileFormatVersions.Office2019)
            .Validate(document, token)
            .Select(Snapshot)
            .ToList();
    }

    private static string? ValidateSavedPackage(
        string tempPath,
        OpenXmlValidationScope scope,
        IReadOnlyList<ValidationErrorSnapshot> baselineErrors,
        CancellationToken token)
    {
        try
        {
            using var document = WordprocessingDocument.Open(tempPath, false, new OpenSettings { AutoSave = false });
            token.ThrowIfCancellationRequested();

            // 自定义属性是整部件删除；保存后重新打开必须确认部件及其包关系已经消失。
            if ((scope & OpenXmlValidationScope.CustomProperties) != 0 && document.CustomFilePropertiesPart is not null)
                return "保存后的文档结构校验失败：自定义属性部件未能完全删除";

            var afterErrors = new OpenXmlValidator(FileFormatVersions.Office2019)
                .Validate(document, token)
                .Select(Snapshot)
                .ToList();
            var newErrors = FindNewErrors(baselineErrors, afterErrors);
            if (newErrors.Count == 0)
            {
                if (baselineErrors.Count > 0)
                {
                    Log.Information(
                        "OpenXML 校验：保留 {Count} 个历史错误，未发现新增错误（{File}）",
                        baselineErrors.Count,
                        Path.GetFileName(tempPath));
                }
                return null;
            }

            Log.Warning(
                "OpenXML 校验：发现新增错误（{File}，历史 {Historical} 个，现存 {Current} 个）",
                Path.GetFileName(tempPath),
                baselineErrors.Count,
                afterErrors.Count);

            var detail = string.Join("；", newErrors.Take(5).Select(e =>
                $"{(string.IsNullOrEmpty(e.PartUri) ? string.Empty : e.PartUri + "：")}"
                + $"{(string.IsNullOrEmpty(e.Path) ? string.Empty : e.Path + "：")}"
                + $"{(e.Count > 1 ? $"新增 {e.Count} 处，" : string.Empty)}{e.Description}"));
            return $"生成的文档未通过 OpenXML 校验（新增 {newErrors.Sum(e => e.Count)} 个错误）：{detail}";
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

    private readonly record struct ValidationFingerprint(
        string PartUri,
        ValidationErrorType ErrorType,
        string Path,
        string NodeName,
        string Description,
        string Id);

    private sealed record ValidationErrorSnapshot(
        ValidationFingerprint Fingerprint,
        string PartUri,
        string Path,
        string Description);

    private static ValidationFingerprint Fingerprint(ValidationErrorInfo error) => new(
        error.Part?.Uri.ToString() ?? string.Empty,
        error.ErrorType,
        error.Path?.XPath ?? string.Empty,
        error.Node?.LocalName ?? string.Empty,
        error.Description ?? string.Empty,
        error.Id ?? string.Empty);

    private static ValidationErrorSnapshot Snapshot(ValidationErrorInfo error) => new(
        Fingerprint(error),
        error.Part?.Uri.ToString() ?? string.Empty,
        error.Path?.XPath ?? string.Empty,
        error.Description ?? string.Empty);

    private static List<(string PartUri, string Path, string Description, int Count)> FindNewErrors(
        IReadOnlyList<ValidationErrorSnapshot> baselineErrors,
        IReadOnlyList<ValidationErrorSnapshot> afterErrors)
    {
        // 多重集合：同指纹错误在编辑后数量增加时才算新增，不能只做字符串集合差集。
        var baselineCounts = new Dictionary<ValidationFingerprint, int>();
        foreach (var error in baselineErrors)
        {
            baselineCounts[error.Fingerprint] = baselineCounts.TryGetValue(error.Fingerprint, out var count) ? count + 1 : 1;
        }

        var afterGroups = new Dictionary<ValidationFingerprint, (ValidationErrorSnapshot Error, int Count)>();
        foreach (var error in afterErrors)
        {
            afterGroups[error.Fingerprint] = afterGroups.TryGetValue(error.Fingerprint, out var group)
                ? (group.Error, group.Count + 1)
                : (error, 1);
        }

        var newErrors = new List<(string PartUri, string Path, string Description, int Count)>();
        foreach (var pair in afterGroups)
        {
            var before = baselineCounts.TryGetValue(pair.Key, out var baselineCount) ? baselineCount : 0;
            var delta = pair.Value.Count - before;
            if (delta <= 0) continue;
            newErrors.Add((
                pair.Value.Error.PartUri,
                pair.Value.Error.Path,
                pair.Value.Error.Description,
                delta));
        }
        return newErrors;
    }

    private static void SaveRootElements(WordprocessingDocument document, OpenXmlValidationScope scope)
    {
        if ((scope & OpenXmlValidationScope.MainDocument) != 0)
            document.MainDocumentPart?.Document?.Save();
        if ((scope & OpenXmlValidationScope.ExtendedProperties) != 0)
            document.ExtendedFilePropertiesPart?.Properties?.Save();
        if ((scope & OpenXmlValidationScope.CustomProperties) != 0)
            document.CustomFilePropertiesPart?.Properties?.Save();
    }

    private static void FlushFileToDisk(string path)
    {
        // File.Replace 只保证命名空间上的原子替换；先把已关闭的临时文件刷到磁盘，
        // 降低突然断电时“目录项已替换但内容尚未落盘”的风险。
        using var stream = new FileStream(path, FileMode.Open, FileAccess.Write, FileShare.None);
        stream.Flush(flushToDisk: true);
    }

    private static void TryDelete(string path)
    {
        try
        {
            if (!File.Exists(path)) return;
            var attributes = File.GetAttributes(path);
            if ((attributes & FileAttributes.ReadOnly) != 0)
                File.SetAttributes(path, attributes & ~FileAttributes.ReadOnly);
            File.Delete(path);
        }
        catch
        {
            // 清理临时文件失败不应掩盖真正的处理结果
        }
    }
}
