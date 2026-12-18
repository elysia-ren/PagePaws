namespace DocBatchMaster.Engines.Processors.OpenXml;

/// <summary>
/// OpenXML 处理器的并行度上限（它们无共享可变状态，可以按文件并行）。
/// 每个文件要打开一个 DOCX 包并解压 XML，内存与句柄随并发增长；
/// 因此按 CPU 核数决定但封顶 4，避免高核心数机器一次打开过多文档。
/// </summary>
public static class OpenXmlParallelism
{
    public static int Default => Math.Clamp(Environment.ProcessorCount / 2, 1, 4);
}
