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
public sealed class OpenXmlCleanMetadataProcessor : FileProcessorBase<CleanMetadataOptions>
{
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
                changed += RemoveRevisionElements(document);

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
        if (main?.Document?.Body is { } body)
        {
            // 删除批注部件前先清掉正文里的批注引用/标记，否则会留下悬空引用
            var references = body.Descendants()
                .Where(e => e is DocumentFormat.OpenXml.Wordprocessing.CommentReference
                    or DocumentFormat.OpenXml.Wordprocessing.CommentRangeStart
                    or DocumentFormat.OpenXml.Wordprocessing.CommentRangeEnd)
                .ToList();
            foreach (var reference in references) reference.Remove();
        }
        foreach (var part in main?.Parts.Where(p => p.OpenXmlPart is WordprocessingCommentsPart).Select(p => p.OpenXmlPart).ToList()
                                   ?? new List<OpenXmlPart>())
        {
            main!.DeletePart(part);
            removed++;
        }
        return removed;
    }

    private static int RemoveRevisionElements(WordprocessingDocument document)
    {
        var body = document.MainDocumentPart?.Document?.Body;
        if (body is null) return 0;
        var revisionElements = body.Descendants()
            .Where(e => e is DocumentFormat.OpenXml.Wordprocessing.ParagraphPropertiesChange
                or DocumentFormat.OpenXml.Wordprocessing.RunPropertiesChange
                or DocumentFormat.OpenXml.Wordprocessing.InsertedRun
                or DocumentFormat.OpenXml.Wordprocessing.DeletedRun
                or DocumentFormat.OpenXml.Wordprocessing.MoveFromRun
                or DocumentFormat.OpenXml.Wordprocessing.MoveToRun
                or DocumentFormat.OpenXml.Wordprocessing.Inserted
                or DocumentFormat.OpenXml.Wordprocessing.Deleted
                or DocumentFormat.OpenXml.Wordprocessing.MoveFrom
                or DocumentFormat.OpenXml.Wordprocessing.MoveTo)
            .ToList();
        var removed = 0;
        foreach (var element in revisionElements)
        {
            try
            {
                if (element is DocumentFormat.OpenXml.Wordprocessing.InsertedRun inserted)
                {
                    foreach (var child in inserted.ChildElements.ToList()) inserted.InsertBeforeSelf(child.CloneNode(true));
                }
                else if (element is DocumentFormat.OpenXml.Wordprocessing.MoveToRun movedTo)
                {
                    foreach (var child in movedTo.ChildElements.ToList()) movedTo.InsertBeforeSelf(child.CloneNode(true));
                }
                element.Remove();
                removed++;
            }
            catch (InvalidOperationException) { }
        }
        return removed;
    }
}
