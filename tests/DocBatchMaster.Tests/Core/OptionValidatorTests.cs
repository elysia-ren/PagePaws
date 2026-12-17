using DocBatchMaster.Engines.Processors.DocEngine;
using DocBatchMaster.Engines.Processors.Formatting;
using DocBatchMaster.Engines.Processors.OpenXml;
using DocBatchMaster.Engines.Validation;

namespace DocBatchMaster.Tests.Core;

public sealed class OptionValidatorTests
{
    [Fact]
    public void DefaultsForAllProcessorsAreValid()
    {
        Assert.Null(OptionValidator.Validate(new ReplaceOptions { FindText = "a" }));
        Assert.Null(OptionValidator.Validate(new ToPdfOptions()));
        Assert.Null(OptionValidator.Validate(new CleanupOptions()));
        Assert.Null(OptionValidator.Validate(new UnifyFormatOptions()));
        Assert.Null(OptionValidator.Validate(new WatermarkOptions()));
        Assert.Null(OptionValidator.Validate(new ImageWidthOptions()));
        Assert.Null(OptionValidator.Validate(new TableStyleOptions()));
        Assert.Null(OptionValidator.Validate(new OpenXmlReplaceOptions { FindText = "a" }));
        Assert.Null(OptionValidator.Validate(new ExtractImagesOptions()));
        Assert.Null(OptionValidator.Validate(new CleanMetadataOptions()));
        Assert.Null(OptionValidator.Validate(new SaveAsDocxOptions()));
    }

    [Fact]
    public void ReplaceValidationMatchesEngineRules()
    {
        Assert.NotNull(OptionValidator.Validate(new ReplaceOptions()));
        Assert.Null(OptionValidator.Validate(new ReplaceOptions { RulesText = "a=>b" }));
        Assert.NotNull(OptionValidator.Validate(new ReplaceOptions { RulesText = "no separator" }));
        Assert.NotNull(OptionValidator.Validate(new ReplaceOptions { RulesText = "=>b" }));
        Assert.Contains("通配符", OptionValidator.Validate(new ReplaceOptions { FindText = "a", UseWildcards = true, MatchWholeWord = true }));
        Assert.NotNull(OptionValidator.Validate(new ReplaceOptions { FindText = "a", SearchBody = false, SearchHeadersFooters = false, SearchNotes = false, SearchComments = false, SearchShapes = false }));
        Assert.NotNull(OptionValidator.Validate(new ReplaceOptions { FindText = "a", FormatFontSize = -1 }));
        Assert.NotNull(OptionValidator.Validate(new ReplaceOptions { FindText = "a", FormatFontSize = double.NaN }));
        // 多规则存在时不再要求单个 FindText
        Assert.Null(OptionValidator.Validate(new ReplaceOptions { RulesText = "甲=>乙\n丙\t丁" }));
    }

    [Fact]
    public void ToPdfValidationRejectsUnknownOptionsInsteadOfSilentlyFallingBack()
    {
        Assert.Null(OptionValidator.Validate(new ToPdfOptions()));
        Assert.Null(OptionValidator.Validate(new ToPdfOptions { PageRange = "1-3", Bookmarks = "标题", OptimizeFor = "屏幕" }));
        Assert.NotNull(OptionValidator.Validate(new ToPdfOptions { PageRange = "3-1" }));
        Assert.Contains("书签", OptionValidator.Validate(new ToPdfOptions { PageRange = "全部", Bookmarks = "标题书签" }));
        Assert.Contains("优化目标", OptionValidator.Validate(new ToPdfOptions { PageRange = "全部", OptimizeFor = "永屏" }));
    }

    [Fact]
    public void WatermarkValidationAllowsDeleteWithoutTextAndValidatesScope()
    {
        Assert.Null(OptionValidator.Validate(new WatermarkOptions { DeleteExisting = true, Text = string.Empty }));
        Assert.NotNull(OptionValidator.Validate(new WatermarkOptions { PageScope = "仅奇数页" }));
        Assert.Null(OptionValidator.Validate(new WatermarkOptions { PageScope = "仅奇偶页" }));
        Assert.NotNull(OptionValidator.Validate(new WatermarkOptions { PageScope = "仅指定节", SectionIndex = 0 }));
        Assert.NotNull(OptionValidator.Validate(new WatermarkOptions { TransparencyPercent = 101 }));
        // 删除模式下不应再要求存在水印图片
        Assert.Null(OptionValidator.Validate(new WatermarkOptions { DeleteExisting = true, ImagePath = @"Z:\missing.png", Text = string.Empty }));
    }

    [Fact]
    public void OtherProcessorValidationRules()
    {
        Assert.NotNull(OptionValidator.Validate(new CleanupOptions { RemoveEmptyParagraphs = false, TrimEdgeSpaces = false, CollapseRepeatedSpaces = false }));
        Assert.NotNull(OptionValidator.Validate(new CleanMetadataOptions { ClearCoreProperties = false, ClearAppProperties = false, RemoveCustomProperties = false }));
        Assert.Null(OptionValidator.Validate(new UnifyFormatOptions { FontNameFarEast = "", FontNameAscii = "", FontSize = 0, FirstLineIndentChars = 0, LineSpacingMultiple = 0, Alignment = " 居中 " }));
        Assert.NotNull(OptionValidator.Validate(new UnifyFormatOptions { Alignment = "中间对齐" }));
        Assert.NotNull(OptionValidator.Validate(new UnifyFormatOptions { SpaceBefore = -1 }));
        Assert.NotNull(OptionValidator.Validate(new ImageWidthOptions { WidthCm = 0 }));
        Assert.NotNull(OptionValidator.Validate(new ImageWidthOptions { IgnoreSmallerThanPoints = -1 }));
        Assert.NotNull(OptionValidator.Validate(new ExtractImagesOptions { MinSizeBytes = -1 }));
        Assert.NotNull(OptionValidator.Validate(new TableStyleOptions { AutoFit = "随机" }));
        Assert.Null(OptionValidator.Validate(new TableStyleOptions { AutoFit = "按窗口" }));
    }

    [Fact]
    public void NonFiniteNumbersAreRejectedForEveryNumericOption()
    {
        Assert.NotNull(OptionValidator.Validate(new ImageWidthOptions { WidthCm = double.NaN }));
        Assert.NotNull(OptionValidator.Validate(new ImageWidthOptions { WidthCm = double.PositiveInfinity }));
        Assert.NotNull(OptionValidator.Validate(new ImageWidthOptions { IgnoreSmallerThanPoints = double.NaN }));
        Assert.NotNull(OptionValidator.Validate(new UnifyFormatOptions { FontSize = double.NaN }));
        Assert.NotNull(OptionValidator.Validate(new UnifyFormatOptions { LineSpacingMultiple = double.PositiveInfinity }));
        Assert.NotNull(OptionValidator.Validate(new UnifyFormatOptions { SpaceBefore = double.NaN }));
        Assert.NotNull(OptionValidator.Validate(new WatermarkOptions { FontSize = double.NaN }));
        Assert.NotNull(OptionValidator.Validate(new WatermarkOptions { Rotation = double.PositiveInfinity }));
        Assert.NotNull(OptionValidator.Validate(new WatermarkOptions { TransparencyPercent = double.NaN }));
        Assert.NotNull(OptionValidator.Validate(new ReplaceOptions { FindText = "a", FormatFontSize = double.PositiveInfinity }));
    }
}
