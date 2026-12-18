using DocBatchMaster.Core.Interfaces;
using DocBatchMaster.Engines.Com;
using DocBatchMaster.Engines.Hosting;
using DocBatchMaster.Engines.Processors.DocEngine;
using DocBatchMaster.Engines.Processors.Formatting;
using DocBatchMaster.Engines.Processors.OpenXml;

namespace DocBatchMaster.Tests.Engines;

/// <summary>
/// 整组引擎集成测试共用一套宿主：
/// - Host 是本进程的 WordComHost，只用于测试里现场构造/检查文档（EngineDocBuilder）；
/// - 所有文档引擎处理器都是 RemoteEngineProcessor，真正执行走 EngineHost 进程（M4b.5：全量测试经宿主路径重跑）。
/// </summary>
public sealed class EngineTestFixture : IDisposable
{
    public EngineTestFixture()
    {
        Available = EngineProbe.Detect().Available;
        Host = new WordComHost();
        // 默认单通道，保证原有集成测试的时序假设不变；压测/需要覆盖时用 DBM_ENGINE_LANES 打开多通道并行。
        var lanes = int.TryParse(Environment.GetEnvironmentVariable("DBM_ENGINE_LANES"), out var parsed) ? Math.Clamp(parsed, 1, 8) : 1;
        Router = new EngineHostRouter
        {
            Lanes = lanes,
            Preference = IntPtr.Size == 8 ? EnginePreference.MicrosoftWord : EnginePreference.Wps,
        };

        DeepReplace = new RemoteEngineProcessor(new WordDeepReplaceProcessor(Host), Router);
        ToPdf = new RemoteEngineProcessor(new WordToPdfProcessor(Host), Router);
        Cleanup = new RemoteEngineProcessor(new WordCleanupProcessor(Host), Router);
        UnifyFormat = new RemoteEngineProcessor(new WordUnifyFormatProcessor(Host), Router);
        Watermark = new RemoteEngineProcessor(new WordWatermarkProcessor(Host), Router);
        ImageWidth = new RemoteEngineProcessor(new WordImageWidthProcessor(Host), Router);
        TableStyle = new RemoteEngineProcessor(new WordTableStyleProcessor(Host), Router);
        SaveAsDocx = new RemoteEngineProcessor(new WordSaveAsDocxProcessor(Host), Router);
        FastReplace = new OpenXmlFastReplaceProcessor();
        ExtractImages = new OpenXmlExtractImagesProcessor();
        CleanMetadata = new OpenXmlCleanMetadataProcessor();
    }

    public bool Available { get; }

    public WordComHost Host { get; }

    public EngineHostRouter Router { get; }

    public IFileProcessor DeepReplace { get; }

    public IFileProcessor ToPdf { get; }

    public IFileProcessor Cleanup { get; }

    public IFileProcessor UnifyFormat { get; }

    public IFileProcessor Watermark { get; }

    public IFileProcessor ImageWidth { get; }

    public IFileProcessor TableStyle { get; }

    public IFileProcessor SaveAsDocx { get; }

    public OpenXmlFastReplaceProcessor FastReplace { get; }

    public OpenXmlExtractImagesProcessor ExtractImages { get; }

    public OpenXmlCleanMetadataProcessor CleanMetadata { get; }

    public void Dispose()
    {
        Router.Dispose();
        Host.Dispose();
    }
}

[CollectionDefinition("Engine")]
public sealed class EngineCollection : ICollectionFixture<EngineTestFixture>;
