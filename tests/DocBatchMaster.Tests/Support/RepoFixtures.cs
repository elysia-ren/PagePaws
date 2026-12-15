namespace DocBatchMaster.Tests.Support;

/// <summary>定位仓库里的 integration 样本目录（tests/fixtures/integration）。</summary>
internal static class RepoFixtures
{
    public static string IntegrationDirectory { get; } = FindIntegrationDirectory();

    private static string FindIntegrationDirectory()
    {
        var directory = new DirectoryInfo(AppContext.BaseDirectory);
        while (directory is not null)
        {
            var candidate = Path.Combine(directory.FullName, "tests", "fixtures", "integration");
            if (Directory.Exists(candidate)) return candidate;
            directory = directory.Parent;
        }
        throw new DirectoryNotFoundException("找不到 tests/fixtures/integration");
    }

    public static string Copy(string name, string destinationDirectory)
    {
        Directory.CreateDirectory(destinationDirectory);
        var destination = Path.Combine(destinationDirectory, name);
        File.Copy(Path.Combine(IntegrationDirectory, name), destination, overwrite: true);
        return destination;
    }
}
