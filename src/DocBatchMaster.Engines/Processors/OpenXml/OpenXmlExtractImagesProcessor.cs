using System.Text;
using DocumentFormat.OpenXml.Packaging;
using DocBatchMaster.Core;
using DocBatchMaster.Core.Interfaces;
using DocBatchMaster.Core.Reporting;

namespace DocBatchMaster.Engines.Processors.OpenXml;

public sealed class ExtractImagesOptions
{
    /// <summary>输出子文件夹后缀，最终文件夹名 = 文档名 + 后缀。</summary>
    public string FolderSuffix { get; set; } = "_图片";

    /// <summary>按内容类型筛选（子串匹配，空表示全部）。</summary>
    public string ContentTypeFilter { get; set; } = string.Empty;

    /// <summary>跳过小于该字节数的图片（0 表示不限制）。</summary>
    public long MinSizeBytes { get; set; }
}

/// <summary>
/// 提取 .docx 里的原始图片到输出目录的子文件夹；已有同名文件不覆盖（自动加序号），
/// 并在该文件夹写一份 UTF-8 BOM 的图片清单 CSV。
/// </summary>
public sealed class OpenXmlExtractImagesProcessor : FileProcessorBase<ExtractImagesOptions>, IFileParallelism
{
    /// <summary>OpenXML 处理器无共享可变状态，可按文件并行；实际并行度由调度器取所有步骤的最小值。</summary>
    public int ParallelFileCount => OpenXmlParallelism.Default;

    private static readonly Encoding Utf8WithBom = new UTF8Encoding(encoderShouldEmitUTF8Identifier: true);

    public override string Id => "openxml.extract_images";

    public override string Name => "提取文档原图";

    public override string Category => "OpenXML 处理";

    public override string Description => "把 .docx 里的原始图片提取到输出目录的子文件夹（不覆盖已有文件），并生成图片清单 CSV";

    public override IReadOnlySet<string> SupportedExtensions { get; } =
        new HashSet<string>(StringComparer.OrdinalIgnoreCase) { ".docx" };

    protected override Task<ProcessResult> ExecuteAsync(ExtractImagesOptions options, FileContext context, CancellationToken token)
    {
        var suffix = string.IsNullOrWhiteSpace(options.FolderSuffix) ? "_图片" : options.FolderSuffix.Trim();
        if (suffix.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0)
            return Task.FromResult(ProcessResult.Fail("图片文件夹后缀不能包含文件名非法字符"));
        if (options.MinSizeBytes < 0)
            return Task.FromResult(ProcessResult.Fail("图片最小字节数不能为负数"));
        var contentTypeFilter = options.ContentTypeFilter?.Trim() ?? string.Empty;

        return Task.FromResult(OpenXmlSupport.Read(context.WorkingPath, document =>
        {
            var imageParts = GetAllImageParts(document)
                .Where(p => string.IsNullOrEmpty(contentTypeFilter)
                    || p.ContentType.Contains(contentTypeFilter, StringComparison.OrdinalIgnoreCase))
                .Where(p => options.MinSizeBytes <= 0 || ImageSize(p) >= options.MinSizeBytes)
                .OrderBy(p => p.Uri.ToString(), StringComparer.OrdinalIgnoreCase)
                .ToList();
            if (imageParts.Count == 0)
                return ProcessResult.Ok("未找到图片，文件未改动", context.WorkingPath);

            var baseName = Path.GetFileNameWithoutExtension(context.WorkingPath);
            var folder = Path.Combine(context.OutputDirectory, baseName + suffix);
            Directory.CreateDirectory(folder);

            var usedNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var manifest = new StringBuilder();
            manifest.Append("序号,文件名,原始部件,内容类型,字节数,来源文档\r\n");
            var extracted = 0;

            foreach (var imagePart in imageParts)
            {
                token.ThrowIfCancellationRequested();
                var partUri = imagePart.Uri.ToString();
                var originalName = Path.GetFileName(partUri);
                if (string.IsNullOrWhiteSpace(originalName)) originalName = "image";
                if (string.IsNullOrWhiteSpace(Path.GetExtension(originalName)))
                    originalName += ExtensionFromContentType(imagePart.ContentType);

                var stem = Path.GetFileNameWithoutExtension(originalName);
                var extension = Path.GetExtension(originalName);
                var fileName = originalName;
                var n = 2;
                while (usedNames.Contains(fileName) || File.Exists(Path.Combine(folder, fileName)))
                {
                    fileName = $"{stem}_{n}{extension}";
                    n++;
                }
                usedNames.Add(fileName);

                var destination = Path.Combine(folder, fileName);
                using (var input = imagePart.GetStream(FileMode.Open, FileAccess.Read))
                using (var output = File.Create(destination))
                {
                    input.CopyTo(output);
                }

                var size = new FileInfo(destination).Length;
                manifest.Append(extracted + 1).Append(',')
                .Append(CsvText.Field(fileName)).Append(',')
                .Append(CsvText.Field(partUri)).Append(',')
                .Append(CsvText.Field(imagePart.ContentType)).Append(',')
                    .Append(size).Append(',')
                .Append(CsvText.Field(Path.GetFileName(context.OriginalPath)))
                    .Append("\r\n");
                extracted++;
            }

            var manifestPath = UniquePath(Path.Combine(folder, "图片清单.csv"));
            File.WriteAllText(manifestPath, manifest.ToString(), Utf8WithBom);

            var message = $"已提取 {extracted} 张图片到 {Path.GetFileName(folder)}（清单：{Path.GetFileName(manifestPath)}）";
            return ProcessResult.Ok(message, context.WorkingPath);
        }, token));
    }

    private static string UniquePath(string path)
    {
        if (!File.Exists(path)) return path;
        var directory = Path.GetDirectoryName(path)!;
        var stem = Path.GetFileNameWithoutExtension(path);
        var extension = Path.GetExtension(path);
        for (var n = 2; ; n++)
        {
            var candidate = Path.Combine(directory, $"{stem}_{n}{extension}");
            if (!File.Exists(candidate)) return candidate;
        }
    }

    private static long ImageSize(ImagePart part)
    {
        try
        {
            using var stream = part.GetStream(FileMode.Open, FileAccess.Read);
            return stream.Length;
        }
        catch (Exception)
        {
            return 0;
        }
    }

    /// <summary>GetPartsOfType 只查直接子部件；图片可能挂在正文、页眉、页脚等部件下，按部件树遍历收集。</summary>
    private static List<ImagePart> GetAllImageParts(WordprocessingDocument document)
    {
        var images = new List<ImagePart>();
        var seen = new HashSet<OpenXmlPart>();
        var queue = new Queue<OpenXmlPartContainer>();
        queue.Enqueue(document);
        while (queue.Count > 0)
        {
            var container = queue.Dequeue();
            foreach (var pair in container.Parts)
            {
                var part = pair.OpenXmlPart;
                if (!seen.Add(part)) continue;
                if (part is ImagePart image) images.Add(image);
                if (part is OpenXmlPartContainer childContainer) queue.Enqueue(childContainer);
            }
        }
        return images;
    }

    private static string ExtensionFromContentType(string contentType) => contentType.ToLowerInvariant() switch
    {
        "image/png" => ".png",
        "image/jpeg" or "image/jpg" => ".jpg",
        "image/gif" => ".gif",
        "image/bmp" => ".bmp",
        "image/tiff" => ".tiff",
        "image/svg+xml" => ".svg",
        "image/x-emf" or "image/emf" => ".emf",
        "image/x-wmf" or "image/wmf" => ".wmf",
        _ => ".bin",
    };

}
