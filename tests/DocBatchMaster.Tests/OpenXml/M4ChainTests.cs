using System.Security.Cryptography;
using System.Text;
using DocumentFormat.OpenXml.Packaging;
using DocBatchMaster.Core;
using DocBatchMaster.Core.Files;
using DocBatchMaster.Core.Interfaces;
using DocBatchMaster.Core.Pipeline;
using DocBatchMaster.Engines.Processors.OpenXml;
using DocBatchMaster.Engines.Processors.DocEngine;
using DocBatchMaster.Tests.Engines;
using DocBatchMaster.Tests.Support;

namespace DocBatchMaster.Tests.OpenXml;

[Collection("Engine")]
public sealed class M4ChainTests(EngineTestFixture engine)
{
    private static FileContext Context(string workingPath) => new()
    {
        OriginalPath = workingPath,
        WorkingPath = workingPath,
        OutputDirectory = Path.GetDirectoryName(workingPath)!,
    };

    private static string Sha256(string path) => Convert.ToHexString(SHA256.HashData(File.ReadAllBytes(path)));

    private static string BuildLegacyDoc(EngineTestFixture engine, string sourceDirectory)
    {
        Directory.CreateDirectory(sourceDirectory);
        var png = Path.Combine(sourceDirectory, "dot.png");
        File.WriteAllBytes(png, EngineDocBuilder.OnePixelPng());

        var intermediate = Path.Combine(sourceDirectory, "legacy_work.docx");
        EngineDocBuilder.Build(engine.Host, intermediate, doc =>
        {
            doc.Content.Text = "LEGACY ALPHA_TOKEN  legacy body.";
            dynamic range = doc.Content;
            range.Collapse(0);
            range.InsertAfter("图片：");
            range = doc.Content;
            range.Collapse(0);
            dynamic picture = doc.InlineShapes.AddPicture(png, false, true, range);
            picture.LockAspectRatio = 0;
            picture.Width = 200f;
            picture.Height = 100f;
        });

        using (var document = WordprocessingDocument.Open(intermediate, true))
        {
            document.PackageProperties.Creator = "Alice";
            document.PackageProperties.LastModifiedBy = "Bob";
            document.PackageProperties.Title = "秘密标题";
            if (document.ExtendedFilePropertiesPart is null)
            {
                document.AddExtendedFilePropertiesPart().Properties =
                    new DocumentFormat.OpenXml.ExtendedProperties.Properties();
            }
            var props = document.ExtendedFilePropertiesPart!.Properties!;
            props.Company = new DocumentFormat.OpenXml.ExtendedProperties.Company("ACME");
            props.Manager = new DocumentFormat.OpenXml.ExtendedProperties.Manager("Boss");
            props.Save();
            document.Save();
        }

        var legacy = Path.Combine(sourceDirectory, "source.doc");
        engine.Host.RunAsync<bool>((handle, _) =>
        {
            dynamic app = handle.App;
            dynamic document = app.Documents.Open(intermediate, ReadOnly: false, AddToRecentFiles: false, NoEncodingDialog: true);
            try
            {
                document.SaveAs2(FileName: legacy, FileFormat: 0);    // wdFormatDocument（.doc 97-2003）
            }
            finally
            {
                try { document.Close(0); } catch { }
            }
            return true;
        }).GetAwaiter().GetResult();
        File.Delete(intermediate);
        File.Delete(png);
        return legacy;
    }

    [Fact]
    public async Task FourStepChain_ConvertThenFastReplaceThenExtractImagesThenCleanMetadata()
    {
        if (!engine.Available) return;

        using var folder = new TempFolder().Create();
        var sourceDirectory = folder.Folder("输入");
        var outputDirectory = folder.Folder("输出");
        var legacy = BuildLegacyDoc(engine, sourceDirectory);
        var originalHash = Sha256(legacy);

        var allowed = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { ".doc", ".docx", ".docm", ".rtf" };
        var inputs = FileCollector.Collect([sourceDirectory], allowed, excludedDirectory: outputDirectory);
        var sourceInput = Assert.Single(inputs);
        Assert.EndsWith(".doc", sourceInput.RelativePath, StringComparison.OrdinalIgnoreCase);

        PipelineStep[] steps =
        [
            new(engine.SaveAsDocx, new SaveAsDocxOptions()),
            new(engine.FastReplace, new OpenXmlReplaceOptions { FindText = "ALPHA_", ReplaceText = "BETA_" }),
            new(engine.ExtractImages, new ExtractImagesOptions()),
            new(engine.CleanMetadata, new CleanMetadataOptions()),
        ];

        var summary = await new BatchPipelineExecutor().ExecuteBatchAsync(
            inputs, steps, outputDirectory, null, CancellationToken.None);

        var result = Assert.Single(summary.Results);
        Assert.True(result.Outcome == FileOutcome.Success, $"结果={result.Outcome}：{result.Message}");
        Assert.Contains("完成 4 步", result.Message);
        Assert.NotNull(result.FinalPath);
        Assert.EndsWith(".docx", result.FinalPath, StringComparison.OrdinalIgnoreCase);
        Assert.True(File.Exists(result.FinalPath));
        Assert.Equal(originalHash, Sha256(legacy));                 // 原 .doc 没被修改

        using (var document = WordprocessingDocument.Open(result.FinalPath!, false))
        {
            var text = document.MainDocumentPart!.Document!.Body!.InnerText;
            Assert.Contains("LEGACY BETA_TOKEN", text);
            Assert.DoesNotContain("ALPHA_TOKEN", text);

            Assert.True(string.IsNullOrEmpty(document.PackageProperties.Creator));
            Assert.True(string.IsNullOrEmpty(document.PackageProperties.LastModifiedBy));
            Assert.True(string.IsNullOrEmpty(document.PackageProperties.Title));
            var extended = document.ExtendedFilePropertiesPart?.Properties?.OuterXml ?? string.Empty;
            Assert.DoesNotContain("ACME", extended);
            Assert.DoesNotContain("Boss", extended);
        }

        var imageFolder = Path.Combine(outputDirectory, "source_图片");
        Assert.True(Directory.Exists(imageFolder), "应生成图片文件夹");
        Assert.Contains(Directory.GetFiles(imageFolder), f => Path.GetExtension(f) is ".png" or ".jpeg" or ".jpg" or ".emf" or ".wmf");
        var manifest = Assert.Single(Directory.GetFiles(imageFolder, "图片清单*.csv"));
        var manifestBytes = File.ReadAllBytes(manifest);
        Assert.True(manifestBytes.Length > 3 && manifestBytes[0] == 0xEF && manifestBytes[1] == 0xBB && manifestBytes[2] == 0xBF);
        Assert.Contains("source.doc", Encoding.UTF8.GetString(manifestBytes, 3, manifestBytes.Length - 3));
    }

    [Fact]
    public async Task SaveAsDocx_SkipsFilesThatAreAlreadyDocx()
    {
        if (!engine.Available) return;

        using var folder = new TempFolder().Create();
        var path = RepoFixtures.Copy("basic.docx", folder.Folder("src"));
        var before = Sha256(path);

        var result = await ((IFileProcessor)engine.SaveAsDocx).ExecuteAsync(
            new SaveAsDocxOptions(), Context(path), CancellationToken.None);

        Assert.True(result.IsSuccess, result.Message);
        Assert.True(result.IsSkipped);
        Assert.Contains("已经是 .docx", result.Message);
        Assert.Equal(before, Sha256(path));
    }
}
