namespace DocBatchMaster.Core.Files;

/// <summary>把拖进来的文件和文件夹整理成批次输入。</summary>
public static class FileCollector
{
    private static readonly EnumerationOptions ScanOptions = new() { RecurseSubdirectories = true, IgnoreInaccessible = true };

    /// <param name="droppedPaths">用户拖入或选择的路径，文件和文件夹都行。</param>
    /// <param name="allowedExtensions">要收的扩展名。</param>
    /// <param name="excludedDirectory">输出目录。落在里面的文件不收，避免把上一次的产物再处理一遍。</param>
    /// <param name="onSourceSkipped">单个源文件无法确认物理身份时回调（路径, 原因）；该文件会被跳过，不影响其他文件。</param>
    public static IReadOnlyList<BatchInput> Collect(
        IEnumerable<string> droppedPaths,
        IReadOnlySet<string> allowedExtensions,
        string? excludedDirectory = null,
        Action<string, string>? onSourceSkipped = null,
        bool preserveFolderHierarchy = true)
    {
        var wanted = new HashSet<string>(allowedExtensions, StringComparer.OrdinalIgnoreCase);
        ResolvedPath? excluded = null;
        if (excludedDirectory is not null)
        {
            if (!PathIdentity.TryResolveOutputRoot(excludedDirectory, out excluded, out var excludedError))
                throw new IOException("无法确认输出目录的真实位置：" + excludedError);
        }

        var sources = new List<(string Source, string Relative)>();
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        void Add(string source, string relative)
        {
            var full = PathNormalizer.Normalize(source);
            if (!PathIdentity.TryResolveExisting(full, out var resolved, out var resolveError))
            {
                onSourceSkipped?.Invoke(full, resolveError);
                return;
            }
            // 有文件身份时优先按卷 + File ID 去重；拿不到 File ID 才退回规范化物理路径。
            var identityKey = resolved.Identity is { } identity
                ? $"id:{identity.VolumeSerialNumber}:{identity.FileIdLow}:{identity.FileIdHigh}"
                : "path:" + resolved.PhysicalPath;
            // 先按输出目录、扩展名、锁文件过滤，再登记身份去重；
            // 否则同一文件的别名（如 .txt 硬链接）先被过滤掉时仍会占用身份，导致真正的 .docx 被误判为重复。
            if (excluded is not null && PathIdentity.IsSameOrInside(resolved.PhysicalPath, excluded.PhysicalPath)) return;
            if (!wanted.Contains(Path.GetExtension(full))) return;
            if (Path.GetFileName(full).StartsWith("~$", StringComparison.Ordinal)) return;              // 引擎打开文档时生成的锁文件
            if (!seen.Add(identityKey)) return;                                                         // 同一个文件只收一次（含别名）
            sources.Add((full, relative));
        }

        foreach (var path in droppedPaths)
        {
            if (File.Exists(path))
            {
                Add(path, Path.GetFileName(path));
            }
            else if (Directory.Exists(path))
            {
                var root = PathNormalizer.Normalize(path);
                foreach (var file in Directory.EnumerateFiles(root, "*", ScanOptions))
                    Add(file, preserveFolderHierarchy
                        ? Path.GetRelativePath(root, file)           // 保留子目录结构
                        : Path.GetFileName(file));                  // 全部平铺
            }
        }

        // 输出相对路径必须唯一，而且同一输出目录下不能有两个文件共用同一个主文件名：
        // 例如 合同.doc 与 合同.docx 都会派生出 合同.docx / 合同.pdf / 合同_图片，
        // 如果只按完整文件名去重，先转换出来的 合同.docx 会被后处理的 合同.docx 覆盖。
        // 因此同一目录下按"主文件名"（不含扩展名）去重，冲突的第二个文件自动加序号。
        var taken = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var result = new List<BatchInput>(sources.Count);
        foreach (var (source, relative) in sources)
        {
            var candidate = relative;
            for (var n = 2; !taken.Add(StemKey(candidate)); n++)
            {
                var directory = Path.GetDirectoryName(relative) ?? "";
                candidate = Path.Combine(directory, $"{Path.GetFileNameWithoutExtension(relative)}_{n}{Path.GetExtension(relative)}");
            }
            result.Add(new BatchInput(source, candidate));
        }
        return result;
    }

    private static string StemKey(string relativePath)
    {
        var directory = Path.GetDirectoryName(relativePath) ?? string.Empty;
        return Path.Combine(directory, Path.GetFileNameWithoutExtension(relativePath));
    }
}
