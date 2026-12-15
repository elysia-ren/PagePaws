namespace DocBatchMaster.Tests.Formatting;

/// <summary>
/// 设置环境变量 DBM_M3_SAMPLES=&lt;目录&gt; 运行 M3 测试时，把各模块的处理前后样本拷到该目录，
/// 供归档/人工比对使用；正常跑测试不会写仓库。
/// </summary>
internal static class M3Samples
{
    private static readonly string? Directory = Environment.GetEnvironmentVariable("DBM_M3_SAMPLES");

    public static void Capture(string fileName, string sourcePath)
    {
        if (string.IsNullOrWhiteSpace(Directory)) return;
        System.IO.Directory.CreateDirectory(Directory);
        System.IO.File.Copy(sourcePath, System.IO.Path.Combine(Directory, fileName), overwrite: true);
    }
}
