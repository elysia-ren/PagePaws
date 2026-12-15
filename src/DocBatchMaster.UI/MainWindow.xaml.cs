using System.ComponentModel;
using System.Windows;
using DocBatchMaster.UI.ViewModels;

namespace DocBatchMaster.UI;

public partial class MainWindow : Window
{
    private readonly MainWindowViewModel _viewModel;

    public MainWindow(MainWindowViewModel viewModel)
    {
        InitializeComponent();
        _viewModel = viewModel;
        DataContext = viewModel;

        Width = viewModel.WindowWidth;
        Height = viewModel.WindowHeight;
        if (viewModel.WindowMaximized) WindowState = WindowState.Maximized;
        Loaded += (_, _) => _viewModel.EnsureEngineChoice();
    }

    private void OnDragOver(object sender, DragEventArgs e)
    {
        e.Effects = e.Data.GetDataPresent(DataFormats.FileDrop) ? DragDropEffects.Copy : DragDropEffects.None;
        e.Handled = true;
    }

    private void OnDrop(object sender, DragEventArgs e)
    {
        if (e.Data.GetData(DataFormats.FileDrop) is string[] paths) _viewModel.AddPaths(paths);
        e.Handled = true;
    }

    private void OnClosing(object? sender, CancelEventArgs e)
    {
        // 最大化时 ActualWidth/Height 是屏幕大小，要记普通状态下的恢复尺寸
        var bounds = WindowState == WindowState.Normal
            ? new Rect(Left, Top, ActualWidth, ActualHeight)
            : RestoreBounds;
        _viewModel.PersistWindowState(bounds.Width, bounds.Height, WindowState == WindowState.Maximized);
    }
}
