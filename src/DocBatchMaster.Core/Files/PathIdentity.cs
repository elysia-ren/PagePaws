using System.ComponentModel;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Win32.SafeHandles;

namespace DocBatchMaster.Core.Files;

/// <summary>文件系统级身份：卷序列号 + 128 位 File ID。</summary>
public readonly record struct PathFileIdentity(ulong VolumeSerialNumber, ulong FileIdLow, ulong FileIdHigh);

/// <summary>
/// 一个路径的真实身份。PhysicalPath 来自 GetFinalPathNameByHandleW，已经展开 Junction、
/// 符号链接、SUBST、映射盘和挂载点；Identity 来自 FileIdInfo，个别文件系统拿不到时会为 null，
/// 此时仍允许按 PhysicalPath 做降级比较；只有最终物理路径也无法解析时才拒绝启动批次。
/// </summary>
public sealed record ResolvedPath(string RequestedPath, string PhysicalPath, PathFileIdentity? Identity);

/// <summary>
/// Core 层的物理路径身份能力。输出目录守卫和文件收集器共用这一套实现，
/// 不把 Win32 P/Invoke 散落在批处理各处。
/// </summary>
public static class PathIdentity
{
    private const uint FileShareAll = 0x00000007;
    private const uint OpenExisting = 3;
    private const uint FileFlagBackupSemantics = 0x02000000;
    private const uint VolumeNameDos = 0x00000000;
    private const int FileIdInfoClass = 18;
    private const uint GenericWrite = 0x40000000;
    private const uint DeleteAccess = 0x00010000;
    private const uint FileShareRead = 0x00000001;
    private const uint CreateNew = 1;
    private const uint FileAttributeNormal = 0x00000080;
    private const int FileDispositionInfoClass = 4;

    public const int ErrorFileExists = 80;
    public const int ErrorAlreadyExists = 183;

    /// <summary>
    /// 创建一个新的工作副本文件并返回带写/删除权限的句柄。句柄绑定的是实际创建的文件：
    /// 之后即使输出目录被换成指向源目录的 Junction，通过句柄删除也绝不会碰到源文件。
    /// </summary>
    internal static SafeFileHandle? CreateNewFileForWrite(string path, out int errorCode, out string error)
    {
        errorCode = 0;
        error = string.Empty;
        var handle = CreateFileW(
            path,
            GenericWrite | DeleteAccess,
            FileShareRead,
            IntPtr.Zero,
            CreateNew,
            FileAttributeNormal,
            IntPtr.Zero);
        if (!handle.IsInvalid) return handle;
        errorCode = Marshal.GetLastWin32Error();
        error = new Win32Exception(errorCode).Message + $"（Win32 错误 {errorCode}）";
        handle.Dispose();
        return null;
    }

    /// <summary>把源流完整写入新建句柄并刷到磁盘；调用方负责关闭句柄（关闭时按标记删除）。</summary>
    internal static void CopyStreamToHandle(Stream source, SafeFileHandle destination)
    {
        var buffer = new byte[81920];
        long offset = 0;
        while (true)
        {
            var read = source.Read(buffer, 0, buffer.Length);
            if (read <= 0) break;
            RandomAccess.Write(destination, buffer.AsSpan(0, read), offset);
            offset += read;
        }
        if (!FlushFileBuffers(destination))
            throw new IOException("写入输出副本后刷盘失败：" + new Win32Exception(Marshal.GetLastWin32Error()).Message);
    }

    /// <summary>把句柄对应的文件标记为“关闭时删除”。只作用于该句柄实际指向的文件，不受路径重定向影响。</summary>
    internal static bool TryMarkForDeletion(SafeFileHandle handle)
    {
        if (handle.IsInvalid || handle.IsClosed) return false;
        var info = new FileDispositionInfo { DeleteFile = 1 };
        return SetFileInformationByHandle(
            handle,
            FileDispositionInfoClass,
            ref info,
            (uint)Marshal.SizeOf<FileDispositionInfo>());
    }

    /// <summary>
    /// 从句柄解析文件的真实物理路径与身份。句柄必须已经指向实际文件（创建或打开成功），
    /// 这样即使路径中的某个目录是 Junction，得到的也是最终目标位置，而不是字符串路径。
    /// </summary>
    internal static bool TryResolveHandle(SafeFileHandle handle, string requestedPath, out ResolvedPath resolved, out string error)
    {
        resolved = null!;
        error = string.Empty;
        if (handle.IsInvalid || handle.IsClosed)
        {
            error = "文件句柄无效";
            return false;
        }

        var physical = GetFinalPath(handle, requestedPath, out error);
        if (physical is null) return false;

        PathFileIdentity? identity = null;
        if (GetFileInformationByHandleEx(
                handle.DangerousGetHandle(),
                FileIdInfoClass,
                out FileIdInfo info,
                (uint)Marshal.SizeOf<FileIdInfo>()))
        {
            identity = new PathFileIdentity(info.VolumeSerialNumber, info.FileIdLow, info.FileIdHigh);
        }

        resolved = new ResolvedPath(requestedPath, physical, identity);
        return true;
    }

    public static bool TryResolveExisting(string path, out ResolvedPath resolved, out string error)
    {
        resolved = null!;
        error = string.Empty;

        string full;
        try
        {
            full = Path.GetFullPath(path);
        }
        catch (Exception ex) when (ex is ArgumentException or NotSupportedException or PathTooLongException)
        {
            error = $"{path}：{ex.Message}";
            return false;
        }

        using var handle = CreateFileW(
            full,
            0,
            FileShareAll,
            IntPtr.Zero,
            OpenExisting,
            FileFlagBackupSemantics,
            IntPtr.Zero);
        if (handle.IsInvalid)
        {
            var code = Marshal.GetLastWin32Error();
            error = $"{full}：{new Win32Exception(code).Message}（Win32 错误 {code}）";
            return false;
        }

        var physical = GetFinalPath(handle, full, out error);
        if (physical is null) return false;

        PathFileIdentity? identity = null;
        if (GetFileInformationByHandleEx(
                handle.DangerousGetHandle(),
                FileIdInfoClass,
                out FileIdInfo info,
                (uint)Marshal.SizeOf<FileIdInfo>()))
        {
            identity = new PathFileIdentity(info.VolumeSerialNumber, info.FileIdLow, info.FileIdHigh);
        }

        resolved = new ResolvedPath(full, physical, identity);
        return true;
    }

    /// <summary>
    /// 解析输出目录。目录可以尚不存在：从最近的已存在祖先取真实路径，再拼回不存在的尾段；
    /// 不存在的组件本身不可能是重解析点。路径中任何已存在组件解析失败时会返回 false（失败即拒绝）。
    /// </summary>
    public static bool TryResolveOutputRoot(string directoryPath, out ResolvedPath resolved, out string error)
    {
        resolved = null!;
        error = string.Empty;

        string full;
        try
        {
            full = Path.GetFullPath(directoryPath);
        }
        catch (Exception ex) when (ex is ArgumentException or NotSupportedException or PathTooLongException)
        {
            error = $"{directoryPath}：{ex.Message}";
            return false;
        }

        if (File.Exists(full))
        {
            error = $"输出路径是一个文件而不是目录：{full}";
            return false;
        }

        if (Directory.Exists(full))
            return TryResolveExisting(full, out resolved, out error);

        var tail = new Stack<string>();
        var current = full;
        while (!Directory.Exists(current))
        {
            if (File.Exists(current))
            {
                error = $"输出路径的上级是一个文件：{current}";
                return false;
            }

            var parent = Path.GetDirectoryName(current);
            if (string.IsNullOrEmpty(parent) || string.Equals(parent, current, StringComparison.OrdinalIgnoreCase))
            {
                error = $"找不到输出目录的已存在上级：{full}";
                return false;
            }

            tail.Push(Path.GetFileName(current));
            current = parent;
        }

        if (!TryResolveExisting(current, out var ancestor, out error)) return false;

        var physical = ancestor.PhysicalPath;
        while (tail.Count > 0) physical = Path.Combine(physical, tail.Pop());
        resolved = new ResolvedPath(full, physical, Identity: null);
        return true;
    }

    /// <summary>candidate 是否等于 root，或位于 root 的目录树内（按真实物理路径比较）。</summary>
    public static bool IsSameOrInside(string candidatePhysicalPath, string rootPhysicalPath)
    {
        var candidate = Path.TrimEndingDirectorySeparator(candidatePhysicalPath);
        var root = Path.TrimEndingDirectorySeparator(rootPhysicalPath);
        if (string.Equals(candidate, root, StringComparison.OrdinalIgnoreCase)) return true;

        var prefix = root.EndsWith(Path.DirectorySeparatorChar) ? root : root + Path.DirectorySeparatorChar;
        return candidate.StartsWith(prefix, StringComparison.OrdinalIgnoreCase);
    }

    /// <summary>
    /// 输出目录守卫：输出目录不能是源文件所在目录或其物理上级，也不能经 Junction/符号链接
    /// 与源文件所在目录相同。输出目录位于源目录内部（普通子目录）是允许的。
    /// 无法取得最终物理路径时拒绝启动批次；File ID 不可用时按物理路径做降级比较。
    /// </summary>
    public static string? ValidateOutputIsolation(string outputRootDir, IEnumerable<string> sourceFiles)
    {
        if (string.IsNullOrWhiteSpace(outputRootDir))
            return "输出目录不能为空。";

        if (!TryResolveOutputRoot(outputRootDir, out var output, out var outputError))
            return "无法确认输出目录的真实位置，为避免写错位置已拒绝启动：" + outputError;

        var directoryCache = new Dictionary<string, ResolvedPath?>(StringComparer.OrdinalIgnoreCase);
        foreach (var sourceFile in sourceFiles)
        {
            if (!TryResolveExisting(sourceFile, out var source, out var sourceError))
                return "无法确认源文件的真实位置，已拒绝启动：" + sourceError;

            if (IsSameOrInside(source.PhysicalPath, output.PhysicalPath))
                return "输出目录不能是源文件所在的目录或它的物理上级（包括经 Junction/符号链接指向的位置），否则会覆盖原文件。请换一个输出目录。";

            // 真实路径包含关系为主；如果两条路径的字符串无法统一（例如不同盘符/卷挂载别名），
            // 再沿源文件的目录祖先逐级比较卷标识 + File ID，避免只看直接父目录。
            if (output.Identity is { } outputIdentity
                && HasAncestorDirectoryWithIdentity(source.PhysicalPath, outputIdentity, directoryCache))
            {
                return "输出目录不能是源文件所在的目录或它的物理上级（包括经 Junction/符号链接指向的位置），否则会覆盖原文件。请换一个输出目录。";
            }
        }

        return null;
    }

    internal static bool HasAncestorDirectoryWithIdentity(
        string filePhysicalPath,
        PathFileIdentity identity,
        Dictionary<string, ResolvedPath?> cache)
    {
        var directory = Path.GetDirectoryName(filePhysicalPath);
        while (!string.IsNullOrEmpty(directory))
        {
            if (!cache.TryGetValue(directory, out var resolved))
            {
                resolved = TryResolveExisting(directory, out var info, out _) ? info : null;
                cache[directory] = resolved;
            }
            if (resolved?.Identity == identity) return true;

            var parent = Path.GetDirectoryName(directory);
            if (string.IsNullOrEmpty(parent) || string.Equals(parent, directory, StringComparison.OrdinalIgnoreCase)) break;
            directory = parent;
        }
        return false;
    }

    private static string? GetFinalPath(SafeFileHandle handle, string fallbackForMessage, out string error)
    {
        error = string.Empty;
        var capacity = 512;
        while (true)
        {
            var buffer = new StringBuilder(capacity);
            var length = GetFinalPathNameByHandleW(handle, buffer, (uint)buffer.Capacity, VolumeNameDos);
            if (length == 0)
            {
                var code = Marshal.GetLastWin32Error();
                error = $"{fallbackForMessage}：{new Win32Exception(code).Message}（Win32 错误 {code}）";
                return null;
            }
            if (length < buffer.Capacity)
                return NormalizeFinalPath(buffer.ToString(0, (int)length));
            capacity = checked((int)length + 1);
        }
    }

    private static string NormalizeFinalPath(string path)
    {
        // GetFinalPathNameByHandleW 对本地路径返回 \\?\C:\...，对网络路径返回 \\?\UNC\...
        if (path.StartsWith(@"\\?\UNC\", StringComparison.OrdinalIgnoreCase))
            path = @"\\" + path["\\\\?\\UNC\\".Length..];
        else if (path.StartsWith(@"\\?\", StringComparison.OrdinalIgnoreCase))
            path = path[4..];
        return Path.GetFullPath(path);
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct FileIdInfo
    {
        public ulong VolumeSerialNumber;
        public ulong FileIdLow;
        public ulong FileIdHigh;
    }

    [StructLayout(LayoutKind.Sequential)]
    private struct FileDispositionInfo
    {
        public byte DeleteFile;
    }

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool FlushFileBuffers(SafeFileHandle hFile);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool SetFileInformationByHandle(
        SafeFileHandle hFile,
        int fileInformationClass,
        ref FileDispositionInfo lpFileInformation,
        uint dwBufferSize);

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern SafeFileHandle CreateFileW(
        string lpFileName,
        uint dwDesiredAccess,
        uint dwShareMode,
        IntPtr lpSecurityAttributes,
        uint dwCreationDisposition,
        uint dwFlagsAndAttributes,
        IntPtr hTemplateFile);

    [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
    private static extern uint GetFinalPathNameByHandleW(
        SafeFileHandle hFile,
        StringBuilder lpszFilePath,
        uint cchFilePath,
        uint dwFlags);

    [DllImport("kernel32.dll", SetLastError = true)]
    private static extern bool GetFileInformationByHandleEx(
        IntPtr hFile,
        int fileInformationClass,
        out FileIdInfo lpFileInformation,
        uint dwBufferSize);
}
