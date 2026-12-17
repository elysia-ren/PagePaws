using DocBatchMaster.Engines.Processors.DocEngine;
using DocBatchMaster.Engines.Processors.Formatting;
using DocBatchMaster.Engines.Processors.OpenXml;

namespace DocBatchMaster.Engines.Validation;

/// <summary>
/// 开始批次前的参数校验。与处理器内部的校验保持一致，UI 提前给出友好提示；
/// 放在 Engines 里以便单元测试直接覆盖所有选项类型。
/// </summary>
public static class OptionValidator
{
    public static string? Validate(object options) => options switch
    {
        ReplaceOptions replace => ValidateReplace(replace),
        ToPdfOptions pdf => ValidateToPdf(pdf),
        CleanupOptions cleanup when !cleanup.RemoveEmptyParagraphs && !cleanup.TrimEdgeSpaces && !cleanup.CollapseRepeatedSpaces
            => "「清理空段落与多余空格」至少勾选一项",
        UnifyFormatOptions format => ValidateUnifyFormat(format),
        WatermarkOptions watermark => ValidateWatermark(watermark),
        ImageWidthOptions image when !double.IsFinite(image.WidthCm) || image.WidthCm <= 0 || image.WidthCm > 200
            => "「统一图片宽度」图片宽度应在 0–200 厘米之间",
        ImageWidthOptions image when !double.IsFinite(image.IgnoreSmallerThanPoints) || image.IgnoreSmallerThanPoints < 0
            => "「统一图片宽度」图片忽略尺寸不能为负数",
        TableStyleOptions table when string.IsNullOrWhiteSpace(table.TableStyle)
            => "「统一表格样式」表格样式名不能为空",
        TableStyleOptions table when table.AutoFit?.Trim() is not ("不修改" or "按内容" or "按窗口" or "")
            => "「统一表格样式」自动调整方式应为“不修改”“按内容”或“按窗口”",
        OpenXmlReplaceOptions fast when string.IsNullOrWhiteSpace(fast.FindText)
            => "「极速纯文本替换（OpenXML）」的查找内容不能为空",
        ExtractImagesOptions extract when !string.IsNullOrWhiteSpace(extract.FolderSuffix)
            && extract.FolderSuffix.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0
            => "「提取文档原图」的图片文件夹后缀不能包含文件名非法字符",
        ExtractImagesOptions extract when extract.MinSizeBytes < 0
            => "「提取文档原图」图片最小字节数不能为负数",
        CleanMetadataOptions clean when !clean.ClearCoreProperties && !clean.ClearAppProperties
            && !clean.RemoveCustomProperties && !clean.RemoveComments && !clean.RemoveRevisions
            => "「清理隐私元数据」至少勾选一项",
        _ => null,
    };

    private static string? ValidateReplace(ReplaceOptions replace)
    {
        if (!string.IsNullOrWhiteSpace(replace.RulesText))
        {
            var lines = replace.RulesText.Replace("\r\n", "\n").Replace('\r', '\n').Split('\n');
            for (var i = 0; i < lines.Length; i++)
            {
                var line = lines[i];
                if (string.IsNullOrWhiteSpace(line)) continue;
                var separator = line.IndexOf("=>", StringComparison.Ordinal);
                if (separator < 0)
                {
                    separator = line.IndexOf('\t');
                }
                if (separator < 0)
                    return $"「全文档深度查找替换」多规则第 {i + 1} 行格式不正确，应为“查找内容=>替换内容”或“查找内容<TAB>替换内容”";
                if (separator == 0)
                    return $"「全文档深度查找替换」多规则第 {i + 1} 行的查找内容不能为空";
            }
        }
        else if (string.IsNullOrWhiteSpace(replace.FindText))
        {
            return "「全文档深度查找替换」的查找内容不能为空";
        }

        if (replace.UseWildcards && replace.MatchWholeWord)
            return "「全文档深度查找替换」的通配符与全字匹配不能同时开启";
        if (!replace.SearchBody && !replace.SearchHeadersFooters && !replace.SearchNotes
            && !replace.SearchComments && !replace.SearchShapes)
            return "「全文档深度查找替换」至少选择一个查找范围";
        if (!double.IsFinite(replace.FormatFontSize) || replace.FormatFontSize < 0)
            return "「全文档深度查找替换」格式条件中的字号必须是非负数（0 表示不限）";
        return null;
    }

    private static string? ValidateToPdf(ToPdfOptions pdf)
    {
        var text = pdf.PageRange?.Trim();
        if (string.IsNullOrEmpty(text) || text is "全部" or "所有" or "all") return ValidatePdfEnums(pdf);
        var parts = text.Replace('～', '-').Replace('—', '-').Split('-', 2, StringSplitOptions.TrimEntries);
        if (parts.Length == 1 && int.TryParse(parts[0], out var single) && single > 0) return ValidatePdfEnums(pdf);
        if (parts.Length == 2 && int.TryParse(parts[0], out var start) && int.TryParse(parts[1], out var end)
            && start > 0 && end >= start) return ValidatePdfEnums(pdf);
        return "「批量转 PDF」页面范围格式应为“全部”、单页如“3”，或区间如“2-5”";
    }

    private static string? ValidatePdfEnums(ToPdfOptions pdf)
    {
        var bookmarks = pdf.Bookmarks?.Trim();
        if (bookmarks is not (null or "" or "无" or "标题" or "Heading" or "headings" or "Word书签" or "Word 书签" or "Word" or "word"))
            return "「批量转 PDF」书签应为“无”“标题”或“Word书签”";
        var optimize = pdf.OptimizeFor?.Trim();
        if (optimize is not (null or "" or "打印" or "屏幕" or "Screen" or "screen"))
            return "「批量转 PDF」优化目标应为“打印”或“屏幕”";
        return null;
    }

    private static string? ValidateUnifyFormat(UnifyFormatOptions format)
    {
        if (!double.IsFinite(format.FontSize) || !double.IsFinite(format.FirstLineIndentChars)
            || !double.IsFinite(format.LineSpacingMultiple) || !double.IsFinite(format.SpaceBefore)
            || !double.IsFinite(format.SpaceAfter))
            return "「统一字体与段落格式」数值参数无效（不能为 NaN 或无穷大）";
        if (format.FontSize < 0 || format.FirstLineIndentChars < 0 || format.LineSpacingMultiple < 0
            || format.SpaceBefore < 0 || format.SpaceAfter < 0)
            return "「统一字体与段落格式」字号、首行缩进、行距、段前/段后间距不能为负数";
        var alignment = format.Alignment?.Trim() ?? string.Empty;
        var hasAlignment = alignment is not ("" or "不修改");
        if (string.IsNullOrWhiteSpace(format.FontNameFarEast) && string.IsNullOrWhiteSpace(format.FontNameAscii)
            && format.FontSize <= 0 && format.FirstLineIndentChars <= 0 && format.LineSpacingMultiple <= 0
            && format.SpaceBefore <= 0 && format.SpaceAfter <= 0 && !hasAlignment)
            return "「统一字体与段落格式」至少设置一项要统一的格式";
        if (alignment is not ("" or "不修改" or "左对齐" or "居中" or "右对齐" or "两端对齐"))
            return "「统一字体与段落格式」段落对齐方式应为“不修改”“左对齐”“居中”“右对齐”或“两端对齐”";
        return null;
    }

    private static string? ValidateWatermark(WatermarkOptions watermark)
    {
        if (!double.IsFinite(watermark.FontSize) || !double.IsFinite(watermark.ImageWidthPercent)
            || !double.IsFinite(watermark.Rotation) || !double.IsFinite(watermark.TransparencyPercent))
            return "「添加文字/图片水印」数值参数无效（不能为 NaN 或无穷大）";
        if (!watermark.DeleteExisting)
        {
            if (string.IsNullOrWhiteSpace(watermark.ImagePath) && string.IsNullOrWhiteSpace(watermark.Text))
                return "「添加文字/图片水印」水印文字不能为空，或者指定水印图片";
            if (!string.IsNullOrWhiteSpace(watermark.ImagePath) && !File.Exists(watermark.ImagePath.Trim()))
                return "「添加文字/图片水印」指定的水印图片不存在";
            if (watermark.FontSize <= 0)
                return "「添加文字/图片水印」水印字号必须大于 0";
            if (watermark.ImageWidthPercent is <= 0 or > 200)
                return "「添加文字/图片水印」图片宽度百分比应在 1–200 之间";
        }
        if (watermark.TransparencyPercent is < 0 or > 100)
            return "「添加文字/图片水印」水印透明度应在 0–100 之间";
        var scope = watermark.PageScope?.Trim() ?? "全部页";
        if (scope is not ("全部页" or "仅首页" or "仅偶数页" or "仅奇偶页" or "仅指定节"))
            return "「添加文字/图片水印」页面范围应为“全部页”“仅首页”“仅偶数页”“仅奇偶页”或“仅指定节”";
        if (scope == "仅指定节" && watermark.SectionIndex < 1)
            return "「添加文字/图片水印」指定节序号必须大于等于 1";
        return null;
    }
}
