using System.Runtime.InteropServices;
using System.Text;

namespace DocBatchMaster.Core.Files;

/// <summary>
/// 路径比较前的统一化：绝对路径 + 展开 8.3 短文件名。
/// 否则同一个目录可能因为写法不同（"PROGRA~1" 与 "Program Files"）比较时被判为不同，沙盒守卫就会失效。
/// </summary>
public static class PathNormalizer
{
    public static string Normalize(string path)
    {
        var full = Path.GetFullPath(path);
        var capacity = 1024;
        while (true)
        {
            var buffer = new StringBuilder(capacity);
            var length = GetLongPathNameW(full, buffer, (uint)buffer.Capacity);
            if (length == 0) return full;
            if (length < capacity) return buffer.ToString(0, (int)length);
            capacity = checked((int)length);
        }
    }

    /// <summary>如果目标文件已存在，返回同目录下加 _2、_3… 的不冲突路径；不存在时原样返回。</summary>
    public static string UniquePath(string path)
    {
        if (!File.Exists(path)) return path;
        var directory = Path.GetDirectoryName(path) ?? string.Empty;
        var stem = Path.GetFileNameWithoutExtension(path);
        var extension = Path.GetExtension(path);
        for (var n = 2; ; n++)
        {
            var candidate = Path.Combine(directory, $"{stem}_{n}{extension}");
            if (!File.Exists(candidate)) return candidate;
        }
    }

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern uint GetLongPathNameW(string shortPath, StringBuilder longPath, uint bufferLength);
}
