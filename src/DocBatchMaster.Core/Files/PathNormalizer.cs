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
        var buffer = new StringBuilder(1024);
        var length = GetLongPathNameW(full, buffer, (uint)buffer.Capacity);
        return length > 0 ? buffer.ToString(0, (int)length) : full;
    }

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern uint GetLongPathNameW(string shortPath, StringBuilder longPath, uint bufferLength);
}
