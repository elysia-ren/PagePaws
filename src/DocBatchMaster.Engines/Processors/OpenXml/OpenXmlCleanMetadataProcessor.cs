using DocumentFormat.OpenXml.ExtendedProperties;
using DocumentFormat.OpenXml.Packaging;
using DocBatchMaster.Core;
using DocBatchMaster.Core.Interfaces;

namespace DocBatchMaster.Engines.Processors.OpenXml;

public sealed class CleanMetadataOptions
{
    /// <summary>清空作者、最后修改者、标题、主题、关键词、备注、类别、修订号、时间等核心属性。</summary>
    public bool ClearCoreProperties { get; set; } = true;

    /// <summary>清空公司、经理、超链接基址、模板等扩展属性。</summary>
    public bool ClearAppProperties { get; set; } = true;

    /// <summary>删除自定义文档属性（custom.xml）。</summary>
    public bool RemoveCustomProperties { get; set; } = true;

    /// <summary>同时清理正文主部件中的批注引用/批注部件（默认否）。</summary>
    public bool RemoveComments { get; set; }

    /// <summary>同时删除文档中的修订记录（接受/拒绝后清除，默认否）。</summary>
    public bool RemoveRevisions { get; set; }

}

/// <summary>清理 .docx 的隐私元数据（核心属性、扩展属性、自定义属性）。</summary>
public sealed class OpenXmlCleanMetadataProcessor : FileProcessorBase<CleanMetadataOptions>, IFileParallelism
{
    /// <summary>OpenXML 处理器无共享可变状态，可按文件并行；实际并行度由调度器取所有步骤的最小值。</summary>
    public int ParallelFileCount => OpenXmlParallelism.Default;

    private static readonly string[] PrivacyElementNames = ["Company", "Manager", "HyperlinkBase", "Template"];

    public override string Id => "openxml.clean_metadata";

    public override string Name => "清理隐私元数据";

    public override string Category => "OpenXML 处理";

    public override string Description => "清除作者、最后修改者、标题、备注、公司、经理、超链接基址、模板和自定义属性";

    public override IReadOnlySet<string> SupportedExtensions { get; } =
        new HashSet<string>(StringComparer.OrdinalIgnoreCase) { ".docx" };

    protected override Task<ProcessResult> ExecuteAsync(CleanMetadataOptions options, FileContext context, CancellationToken token)
    {
        if (!options.ClearCoreProperties && !options.ClearAppProperties && !options.RemoveCustomProperties
            && !options.RemoveComments && !options.RemoveRevisions)
            return Task.FromResult(ProcessResult.Fail("至少勾选一项需要清理的内容"));

        var validationScope = OpenXmlValidationScope.None;
        if (options.ClearCoreProperties) validationScope |= OpenXmlValidationScope.CoreProperties;
        if (options.ClearAppProperties) validationScope |= OpenXmlValidationScope.ExtendedProperties;
        if (options.RemoveCustomProperties) validationScope |= OpenXmlValidationScope.CustomProperties;
        if (options.RemoveComments || options.RemoveRevisions) validationScope |= OpenXmlValidationScope.MainDocument;

        return Task.FromResult(OpenXmlSupport.Edit(context.WorkingPath, document =>
        {
            var changed = 0;

            if (options.ClearCoreProperties)
                changed += ClearCoreProperties(document);

            if (options.ClearAppProperties)
                changed += ClearAppProperties(document.ExtendedFilePropertiesPart?.Properties);

            if (options.RemoveCustomProperties)
            {
                var customPart = document.CustomFilePropertiesPart;
                if (customPart is not null)
                {
                    document.DeletePart(customPart);
                    changed++;
                }
            }

            if (options.RemoveComments)
                changed += RemoveCommentsPart(document);

            if (options.RemoveRevisions)
            {
                var revisions = RemoveRevisionElements(document);
                if (revisions.Error is not null)
                    return (ProcessResult.Fail(revisions.Error), false);
                changed += revisions.Removed;
            }

            return changed == 0
                ? (ProcessResult.Ok("未发现可清理的隐私元数据，文件未改动", context.WorkingPath), false)
                : (ProcessResult.Ok($"已清理 {changed} 项隐私元数据", context.WorkingPath), true);
        }, validationScope, token));
    }

    private static int ClearCoreProperties(WordprocessingDocument document)
    {
        var properties = document.PackageProperties;
        var changed = 0;
        changed += Clear(() => properties.Title, value => properties.Title = value);
        changed += Clear(() => properties.Subject, value => properties.Subject = value);
        changed += Clear(() => properties.Creator, value => properties.Creator = value);
        changed += Clear(() => properties.Keywords, value => properties.Keywords = value);
        changed += Clear(() => properties.Description, value => properties.Description = value);
        changed += Clear(() => properties.LastModifiedBy, value => properties.LastModifiedBy = value);
        changed += Clear(() => properties.Revision, value => properties.Revision = value);
        changed += Clear(() => properties.Category, value => properties.Category = value);
        changed += Clear(() => properties.ContentStatus, value => properties.ContentStatus = value);
        changed += Clear(() => properties.Identifier, value => properties.Identifier = value);
        changed += Clear(() => properties.Language, value => properties.Language = value);
        changed += Clear(() => properties.Version, value => properties.Version = value);

        if (properties.LastPrinted is not null)
        {
            properties.LastPrinted = null;
            changed++;
        }
        if (properties.Created is not null)
        {
            properties.Created = null;
            changed++;
        }
        if (properties.Modified is not null)
        {
            properties.Modified = null;
            changed++;
        }
        return changed;
    }

    private static int Clear(Func<string?> getter, Action<string?> setter)
    {
        if (string.IsNullOrEmpty(getter())) return 0;
        setter(string.Empty);
        return 1;
    }

    private static int ClearAppProperties(Properties? properties)
    {
        if (properties is null) return 0;
        var changed = 0;
        foreach (var child in properties.ChildElements.ToList())
        {
            if (!PrivacyElementNames.Contains(child.LocalName, StringComparer.Ordinal)) continue;
            if (string.IsNullOrWhiteSpace(child.InnerText)) continue;
            child.Remove();
            changed++;
        }
        return changed;
    }

    private static int RemoveCommentsPart(WordprocessingDocument document)
    {
        var removed = 0;
        var main = document.MainDocumentPart;
        foreach (var root in StoryRoots(document))
        {
            // 删除批注部件前先清掉所有故事部件里的批注引用/标记，否则页眉/脚注等会留下悬空引用
            var references = root.Descendants()
                .Where(e => e is DocumentFormat.OpenXml.Wordprocessing.CommentReference
                    or DocumentFormat.OpenXml.Wordprocessing.CommentRangeStart
                    or DocumentFormat.OpenXml.Wordprocessing.CommentRangeEnd)
                .ToList();
            foreach (var reference in references) reference.Remove();
        }

        // 现代 Word 的批注可能还带 commentsExtended / commentsIds / people / authors 等关联部件，
        // 一并删除，避免留下指向已删批注的孤立关系。
        static bool IsCommentRelated(OpenXmlPart part) => part is WordprocessingCommentsPart
            or WordprocessingCommentsExPart or WordprocessingCommentsIdsPart
            or WordprocessingPeoplePart or CommentAuthorsPart or WordCommentsExtensiblePart;

        foreach (var (container, part) in new[] { (main as OpenXmlPartContainer, (IEnumerable<OpenXmlPart>?)main?.Parts.Select(p => p.OpenXmlPart)),
                                                  (document as OpenXmlPartContainer, (IEnumerable<OpenXmlPart>?)document.Parts.Select(p => p.OpenXmlPart)) })
        {
            if (container is null || part is null) continue;
            foreach (var candidate in part.Where(IsCommentRelated).ToList())
            {
                container.DeletePart(candidate);
                removed++;
            }
        }
        return removed;
    }

    /// <summary>所有可能包含修订或批注锚点的故事根元素：正文、页眉、页脚、脚注、尾注。</summary>
    private static IEnumerable<DocumentFormat.OpenXml.OpenXmlElement> StoryRoots(WordprocessingDocument document)
    {
        var main = document.MainDocumentPart;
        if (main is null) yield break;
        if (main.Document?.Body is { } body) yield return body;
        foreach (var header in main.HeaderParts)
            if (header.Header is { } root) yield return root;
        foreach (var footer in main.FooterParts)
            if (footer.Footer is { } root) yield return root;
        if (main.FootnotesPart?.Footnotes is { } footnotes) yield return footnotes;
        if (main.EndnotesPart?.Endnotes is { } endnotes) yield return endnotes;
    }

    /// <summary>
    /// 清除修订记录：接受插入与移入内容、丢弃删除与移出内容、移除格式变更记录。
    /// 段落标记/表格单元格级修订在当前实现中无法安全接受，遇到时明确失败，绝不静默写出半成品。
    /// </summary>
    private static (int Removed, string? Error) RemoveRevisionElements(WordprocessingDocument document)
    {
        var roots = StoryRoots(document).ToList();
        if (roots.Count == 0) return (0, null);

        const string unsupported = "文档包含段落标记或表格单元格级修订，当前 OpenXML 清理无法安全处理；请在 Word/WPS 中接受或拒绝修订后再清理";
        foreach (var root in roots)
        {
            var hasParagraphMarkRevision = root.Descendants<DocumentFormat.OpenXml.Wordprocessing.ParagraphProperties>()
                .Any(p => p.GetFirstChild<DocumentFormat.OpenXml.Wordprocessing.RunProperties>() is { } rp
                          && rp.ChildElements.Any(c => c is DocumentFormat.OpenXml.Wordprocessing.Inserted
                              or DocumentFormat.OpenXml.Wordprocessing.Deleted
                              or DocumentFormat.OpenXml.Wordprocessing.MoveFrom
                              or DocumentFormat.OpenXml.Wordprocessing.MoveTo));
            var hasCellRevision = root.Descendants<DocumentFormat.OpenXml.Wordprocessing.TableCell>()
                .Any(c => c.TableCellProperties is { } cp && cp.ChildElements.Any(e => e is DocumentFormat.OpenXml.Wordprocessing.CellDeletion
                    or DocumentFormat.OpenXml.Wordprocessing.CellInsertion
                    or DocumentFormat.OpenXml.Wordprocessing.CellMerge));
            if (hasParagraphMarkRevision || hasCellRevision)
                return (0, unsupported);
        }

        var removed = 0;
        foreach (var root in roots)
        {
            // 整行修订：删除的行直接删行；插入的行接受并去掉标记
            foreach (var row in root.Descendants<DocumentFormat.OpenXml.Wordprocessing.TableRow>().ToList())
            {
                if (row.TableRowProperties is not { } trPr) continue;
                if (trPr.ChildElements.Any(c => c is DocumentFormat.OpenXml.Wordprocessing.Deleted or DocumentFormat.OpenXml.Wordprocessing.MoveFrom))
                {
                    row.Remove();
                    removed++;
                    continue;
                }
                foreach (var marker in trPr.ChildElements.Where(c => c is DocumentFormat.OpenXml.Wordprocessing.Inserted or DocumentFormat.OpenXml.Wordprocessing.MoveTo).ToList())
                {
                    marker.Remove();
                    removed++;
                }
            }

            // 从文档末尾向前处理，嵌套的修订容器先处理内层
            foreach (var element in root.Descendants().Reverse().ToList())
            {
                if (element.Parent is null) continue;
                if (element is DocumentFormat.OpenXml.Wordprocessing.InsertedRun inserted)
                {
                    foreach (var child in inserted.ChildElements.ToList())
                    {
                        inserted.InsertBeforeSelf(child.CloneNode(true));
                    }
                    inserted.Remove();
                    removed++;
                }
                else if (element is DocumentFormat.OpenXml.Wordprocessing.MoveToRun movedTo)
                {
                    foreach (var child in movedTo.ChildElements.ToList())
                    {
                        movedTo.InsertBeforeSelf(child.CloneNode(true));
                    }
                    movedTo.Remove();
                    removed++;
                }
                else if (element is DocumentFormat.OpenXml.Wordprocessing.DeletedRun
                    or DocumentFormat.OpenXml.Wordprocessing.MoveFromRun
                    or DocumentFormat.OpenXml.Wordprocessing.DeletedText
                    or DocumentFormat.OpenXml.Wordprocessing.DeletedFieldCode)
                {
                    element.Remove();
                    removed++;
                }
                else if (IsChangeRecord(element))
                {
                    element.Remove();
                    removed++;
                }
                else if (element is DocumentFormat.OpenXml.Wordprocessing.MoveFromRangeStart
                    or DocumentFormat.OpenXml.Wordprocessing.MoveFromRangeEnd
                    or DocumentFormat.OpenXml.Wordprocessing.MoveToRangeStart
                    or DocumentFormat.OpenXml.Wordprocessing.MoveToRangeEnd)
                {
                    element.Remove();
                    removed++;
                }
            }

            // 仍残留不认识的段落/行级修订标记：明确失败，而不是写出残留修订的半成品
            if (root.Descendants().Any(e => e is DocumentFormat.OpenXml.Wordprocessing.Inserted
                    or DocumentFormat.OpenXml.Wordprocessing.Deleted
                    or DocumentFormat.OpenXml.Wordprocessing.MoveFrom
                    or DocumentFormat.OpenXml.Wordprocessing.MoveTo))
            {
                return (0, unsupported);
            }
        }
        return (removed, null);
    }

    private static bool IsChangeRecord(DocumentFormat.OpenXml.OpenXmlElement element)
        => element is DocumentFormat.OpenXml.Wordprocessing.ParagraphPropertiesChange
            or DocumentFormat.OpenXml.Wordprocessing.RunPropertiesChange
            or DocumentFormat.OpenXml.Wordprocessing.ParagraphMarkRunPropertiesChange
            or DocumentFormat.OpenXml.Wordprocessing.SectionPropertiesChange
            or DocumentFormat.OpenXml.Wordprocessing.TablePropertiesChange
            or DocumentFormat.OpenXml.Wordprocessing.TableCellPropertiesChange
            or DocumentFormat.OpenXml.Wordprocessing.TableRowPropertiesChange
            or DocumentFormat.OpenXml.Wordprocessing.TableGridChange
            or DocumentFormat.OpenXml.Wordprocessing.NumberingChange
            or DocumentFormat.OpenXml.Wordprocessing.TablePropertyExceptionsChange;

}
