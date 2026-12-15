using DocBatchMaster.Engines.Com;
using DocBatchMaster.Engines.Processors.DocEngine;
using DocBatchMaster.Engines.Processors.Formatting;

namespace DocBatchMaster.Tests.Engines;

/// <summary>整组引擎集成测试共用一个 WordComHost，避免每个测试都起停一次引擎。</summary>
public sealed class EngineTestFixture : IDisposable
{
    public EngineTestFixture()
    {
        Available = EngineProbe.Detect().Available;
        Host = new WordComHost();
        DeepReplace = new WordDeepReplaceProcessor(Host);
        ToPdf = new WordToPdfProcessor(Host);
        Cleanup = new WordCleanupProcessor(Host);
        UnifyFormat = new WordUnifyFormatProcessor(Host);
        Watermark = new WordWatermarkProcessor(Host);
        ImageWidth = new WordImageWidthProcessor(Host);
        TableStyle = new WordTableStyleProcessor(Host);
    }

    public bool Available { get; }

    public WordComHost Host { get; }

    public WordDeepReplaceProcessor DeepReplace { get; }

    public WordToPdfProcessor ToPdf { get; }

    public WordCleanupProcessor Cleanup { get; }

    public WordUnifyFormatProcessor UnifyFormat { get; }

    public WordWatermarkProcessor Watermark { get; }

    public WordImageWidthProcessor ImageWidth { get; }

    public WordTableStyleProcessor TableStyle { get; }

    public void Dispose() => Host.Dispose();
}

[CollectionDefinition("Engine")]
public sealed class EngineCollection : ICollectionFixture<EngineTestFixture>;
