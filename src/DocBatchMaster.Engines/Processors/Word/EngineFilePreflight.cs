using DocBatchMaster.Core;
using DocBatchMaster.Core.Files;

namespace DocBatchMaster.Engines.Processors.DocEngine;

/// <summary>交给引擎之前先做不启动引擎的体检：明显加密/损坏/改了后缀的文件直接给出原因，别让 WPS 卡到看门狗超时。</summary>
internal static class EngineFilePreflight
{
    public static ProcessResult? Check(string path)
    {
        return FileInspector.Inspect(path) switch
        {
            FileHealth.Ok => null,
            FileHealth.LegacyOrProtected => ProcessResult.Fail("文档可能受密码保护，或实际是改了后缀的旧格式（如 .doc）；请确认后重新处理"),
            FileHealth.WrongExtension => ProcessResult.Fail("文件后缀与实际格式不符（可能是改了后缀的文件或空文件），无法处理"),
            FileHealth.Corrupt => ProcessResult.Fail("文件已损坏（OOXML 容器不完整），无法处理"),
            FileHealth.Unreadable => ProcessResult.Fail("文件无法读取或被占用"),
            _ => ProcessResult.Fail("文件检查未通过，无法处理"),
        };
    }
}
