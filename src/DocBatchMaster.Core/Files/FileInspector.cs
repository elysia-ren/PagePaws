using System.IO.Compression;
using System.Xml.Linq;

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
            var contentTypes = FindEntry(archive, "[Content_Types].xml");
            if (contentTypes is null) return false;

            // 至少要有根关系，并且根关系指向的主文档部件及其内容类型真实存在；
            // 只含一个空 [Content_Types].xml 或仅条目名的 ZIP 不能当作合法文档交给后面的处理器。
            // 内容类型既可以用 Override（Word 常见）也可以用 Default 按扩展名声明（OpenXML SDK 生成的文件），两者都要支持。
            var rels = FindEntry(archive, "_rels/.rels");
            if (rels is null) return false;
            using var relsStream = rels.Open();
            var relationships = XDocument.Load(relsStream);
            var mainRelationshipType = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument";
            var relationship = relationships.Root!.Elements().FirstOrDefault(e => e.Name.LocalName == "Relationship"
                && string.Equals((string?)e.Attribute("Type"), mainRelationshipType, StringComparison.OrdinalIgnoreCase));
            var mainPartName = ((string?)relationship?.Attribute("Target") ?? string.Empty).TrimStart('/');
            if (string.IsNullOrWhiteSpace(mainPartName)) return false;
            var mainEntry = FindEntry(archive, mainPartName);
            if (mainEntry is null) return false;

            using var typesStream = contentTypes.Open();
            var types = XDocument.Load(typesStream);
            const string mainContentType = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml";
            var mainExtension = Path.GetExtension(mainPartName).TrimStart('.');
            var hasMainType = types.Root?.Elements().Any(e =>
                e.Name.LocalName == "Override"
                && string.Equals(((string?)e.Attribute("PartName") ?? string.Empty).TrimStart('/'), mainPartName, StringComparison.OrdinalIgnoreCase)
                && string.Equals((string?)e.Attribute("ContentType"), mainContentType, StringComparison.OrdinalIgnoreCase)) == true
                || types.Root?.Elements().Any(e =>
                    e.Name.LocalName == "Default"
                    && string.Equals((string?)e.Attribute("Extension"), mainExtension, StringComparison.OrdinalIgnoreCase)
                    && string.Equals((string?)e.Attribute("ContentType"), mainContentType, StringComparison.OrdinalIgnoreCase)) == true;
            if (!hasMainType) return false;

            // 主文档必须是非空、可读取的 XML 根；CRC 损坏的条目会在读取时抛 InvalidDataException。
            using var mainStream = mainEntry.Open();
            var main = XDocument.Load(mainStream);
            return main.Root is not null;
        }
        catch (Exception ex) when (ex is InvalidDataException or NotSupportedException or System.Xml.XmlException or IOException)
        {
            return false;
        }
    }

    private static ZipArchiveEntry? FindEntry(ZipArchive archive, string name)
    {
        foreach (var entry in archive.Entries)
        {
            if (string.Equals(entry.FullName.Replace('\\', '/'), name.Replace('\\', '/'), StringComparison.OrdinalIgnoreCase))
                return entry;
        }
        return null;
    }
}
