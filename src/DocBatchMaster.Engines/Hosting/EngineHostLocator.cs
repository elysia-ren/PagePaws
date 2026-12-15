using DocBatchMaster.Engines.Com;

namespace DocBatchMaster.Engines.Hosting;

/// <summary>找 EngineHost.{x64|x86}.exe：发布目录、环境变量 DBM_ENGINE_HOST_DIR、开发时的仓库构建目录。</summary>
public static class EngineHostLocator
{
    public static string? Find(EngineBitness bitness, string? overrideDirectory = null)
    {
        var arch = bitness == EngineBitness.X64 ? "x64" : "x86";
        var specific = $"EngineHost.{arch}.exe";
        var generic = "EngineHost.exe";
        var candidates = new List<string>();

        void AddDirectory(string? directory)
        {
            if (string.IsNullOrWhiteSpace(directory)) return;
            candidates.Add(Path.Combine(directory, specific));
            candidates.Add(Path.Combine(directory, generic));
            candidates.Add(Path.Combine(directory, arch, specific));
            candidates.Add(Path.Combine(directory, arch, generic));
            candidates.Add(Path.Combine(directory, "hosts", arch, specific));
            candidates.Add(Path.Combine(directory, "hosts", arch, generic));
        }

        AddDirectory(Environment.GetEnvironmentVariable("DBM_ENGINE_HOST_DIR"));
        AddDirectory(overrideDirectory);
        AddDirectory(AppContext.BaseDirectory);

        // 开发环境：从当前输出目录往上找仓库根 DocBatchMaster.slnx，再到 EngineHost 的 bin 目录找
        var directory = new DirectoryInfo(AppContext.BaseDirectory);
        while (directory is not null)
        {
            if (File.Exists(Path.Combine(directory.FullName, "DocBatchMaster.slnx")))
            {
                var hostRoot = Path.Combine(directory.FullName, "src", "DocBatchMaster.EngineHost");
                if (Directory.Exists(hostRoot))
                {
                    var built = Directory.EnumerateFiles(hostRoot, specific, SearchOption.AllDirectories)
                        .Where(path => path.Contains($"{Path.DirectorySeparatorChar}bin{Path.DirectorySeparatorChar}", StringComparison.OrdinalIgnoreCase))
                        .OrderByDescending(File.GetLastWriteTimeUtc)
                        .FirstOrDefault();
                    if (built is not null) candidates.Add(built);
                }
                break;
            }
            directory = directory.Parent;
        }

        foreach (var candidate in candidates)
        {
            if (File.Exists(candidate)) return Path.GetFullPath(candidate);
        }
        return null;
    }
}
