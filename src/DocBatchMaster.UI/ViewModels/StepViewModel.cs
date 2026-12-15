using CommunityToolkit.Mvvm.ComponentModel;
using DocBatchMaster.Core.Interfaces;

namespace DocBatchMaster.UI.ViewModels;

/// <summary>步骤面板里的一张卡片：处理器 + 它的参数对象（由 DataTemplate 渲染）。</summary>
public partial class StepViewModel : ObservableObject
{
    public StepViewModel(IFileProcessor processor)
    {
        Processor = processor;
        Options = processor.CreateDefaultOptions();
    }

    public IFileProcessor Processor { get; }

    public object Options { get; }

    /// <summary>未启用的步骤在开始处理时会被跳过。</summary>
    [ObservableProperty] private bool _isEnabled = true;
}
