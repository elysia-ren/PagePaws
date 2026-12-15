using System.IO.Compression;

namespace DocBatchMaster.Core.Files;

public enum FileHealth
{
    Ok,

    /// <summary>后缀和实际内容对不上，例如把 txt 改名成了 .docx。</summary>
    WrongExtension,

    /// <summary>后缀是 .docx，内容却是 OLE 复合文件：要么带了密码，要么其实是改了后缀的旧格式。路线 3 打不开，只能交给文档引擎。</summary>
    LegacyOrProtected,

    /// <summary>OOXML 的 zip 容器打不开或缺少必需部件（明显损坏）。</summary>
    Corrupt,

    Unreadable,
}

/// <summary>只读文件做体检，不启动任何文档引擎。</summary>
public static class FileInspector
{
    private static readonly byte[] OleSignature = { 0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1 };

    public static FileHealth Inspect(string path)
    {
        var extension = Path.GetExtension(path).ToLowerInvariant();
        try
        {
            // FileShare.ReadWrite：文档正被引擎打开时也允许读
            using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            var head = new byte[OleSignature.Length];
            var read = stream.Read(head, 0, head.Length);

            var isZip = read >= 2 && head[0] == 0x50 && head[1] == 0x4B;                        // OOXML 本质是 zip，以 "PK" 开头
            var isOle = read == OleSignature.Length && head.AsSpan().SequenceEqual(OleSignature);

            if (extension is ".docx" or ".docm" or ".xlsx" or ".pptx")
            {
                if (isOle) return FileHealth.LegacyOrProtected;
                if (!isZip) return FileHealth.WrongExtension;
                return IsValidOoxmlPackage(stream) ? FileHealth.Ok : FileHealth.Corrupt;
            }

            return FileHealth.Ok;    // 其余格式交给引擎自己判断
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            return FileHealth.Unreadable;
        }
    }

    private static bool IsValidOoxmlPackage(Stream stream)
    {
        try
        {
            stream.Position = 0;
            using var archive = new ZipArchive(stream, ZipArchiveMode.Read, leaveOpen: true);
            return archive.Entries.Any(e =>
                string.Equals(e.FullName, "[Content_Types].xml", StringComparison.OrdinalIgnoreCase));
        }
        catch (Exception ex) when (ex is InvalidDataException or NotSupportedException)
        {
            return false;
        }
    }
}
