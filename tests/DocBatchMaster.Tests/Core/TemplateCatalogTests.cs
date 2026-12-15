using DocBatchMaster.Core;
using DocBatchMaster.Core.Interfaces;
using DocBatchMaster.Core.Templates;

namespace DocBatchMaster.Tests.Core;

public sealed class TemplateCatalogTests
{
    private sealed class SampleOptions;

    private sealed class FakeProcessor(Type optionsType) : IFileProcessor
    {
        public string Id => "fake.processor";
        public string Name => "假处理器";
        public string Category => "测试";
        public string Description => "只用于模板校验测试";
        public IReadOnlySet<string> SupportedExtensions { get; } = new HashSet<string> { ".docx" };
        public Type OptionsType => optionsType;
        public object CreateDefaultOptions() => Activator.CreateInstance(optionsType)!;
        public Task<ProcessResult> ExecuteAsync(object options, FileContext context, CancellationToken token)
            => Task.FromResult(ProcessResult.Ok("ok"));
    }

    [Fact]
    public void 漏配模板时产生警告并把类型报出来()
    {
        var processor = new FakeProcessor(typeof(SampleOptions));
        var warnings = new List<string>();

        TemplateCatalog.Validate([processor], [], warnings.Add);

        var warning = Assert.Single(warnings);
        Assert.Contains("fake.processor", warning);
        Assert.Contains(nameof(SampleOptions), warning);
    }

    [Fact]
    public void 有模板时不产生警告()
    {
        var processor = new FakeProcessor(typeof(SampleOptions));
        var warnings = new List<string>();

        TemplateCatalog.Validate([processor], [typeof(SampleOptions)], warnings.Add);

        Assert.Empty(warnings);
    }

    [Fact]
    public void 找出漏配模板的参数类型且去重()
    {
        var processors = new IFileProcessor[]
        {
            new FakeProcessor(typeof(SampleOptions)),
            new FakeProcessor(typeof(SampleOptions)),
            new FakeProcessor(typeof(string)),
        };

        var missing = TemplateCatalog.FindMissingTemplates(processors, [typeof(SampleOptions)]);

        Assert.Equal([typeof(string)], missing);
    }
}
