using System.ComponentModel;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using DocBatchMaster.UI.ViewModels;

namespace DocBatchMaster.UI;

public partial class MainWindow : Window
{
    private readonly MainWindowViewModel _viewModel;
    private bool _closeRequested;

    public MainWindow(MainWindowViewModel viewModel)
    {
        InitializeComponent();
        _viewModel = viewModel;
        DataContext = viewModel;

        Width = viewModel.WindowWidth;
        Height = viewModel.WindowHeight;
        if (viewModel.WindowMaximized) WindowState = WindowState.Maximized;
        Loaded += (_, _) => _viewModel.EnsureEngineChoice();
        _viewModel.PropertyChanged += OnViewModelPropertyChanged;
    }

    private void OnDragOver(object sender, DragEventArgs e)
    {
        if (_viewModel.IsRunning)
        {
            e.Effects = DragDropEffects.None;
            e.Handled = true;
            return;
        }
        e.Effects = e.Data.GetDataPresent(DataFormats.FileDrop) ? DragDropEffects.Copy : DragDropEffects.None;
        e.Handled = true;
    }

    private void OnDrop(object sender, DragEventArgs e)
    {
        if (_viewModel.IsRunning)
        {
            e.Handled = true;
            return;
        }
        if (e.Data.GetData(DataFormats.FileDrop) is string[] paths) _viewModel.AddPaths(paths);
        e.Handled = true;
    }

    private void OnChooseFilesClick(object sender, MouseButtonEventArgs e)
    {
        if (_viewModel.IsRunning)
        {
            e.Handled = true;
            return;
        }
        if (_viewModel.AddFilesCommand.CanExecute(null)) _viewModel.AddFilesCommand.Execute(null);
        e.Handled = true;
    }

    private void OnComboBoxPreviewMouseLeftButtonDown(object sender, MouseButtonEventArgs e)
    {
        if (sender is ComboBox combo && !combo.IsDropDownOpen)
        {
            combo.IsDropDownOpen = true;
            e.Handled = true;
        }
    }

    private void OnClosing(object? sender, CancelEventArgs e)
    {
        // 运行中关闭窗口：先取消批次，等它把当前文件收尾、写完报告后自动再关，
        // 避免 OnExit 立即释放宿主/路由器导致报告与界面显示成被打断的失败。
        if (_viewModel.IsRunning)
        {
            e.Cancel = true;
            if (!_closeRequested)
            {
                _closeRequested = true;
                _viewModel.CancelIfRunning();
            }
            return;
        }
        // 最大化时 ActualWidth/Height 是屏幕大小，要记普通状态下的恢复尺寸
        var bounds = WindowState == WindowState.Normal
            ? new Rect(Left, Top, ActualWidth, ActualHeight)
            : RestoreBounds;
        _viewModel.PersistWindowState(bounds.Width, bounds.Height, WindowState == WindowState.Maximized);
    }

    private void OnViewModelPropertyChanged(object? sender, PropertyChangedEventArgs e)
    {
        if (e.PropertyName == nameof(MainWindowViewModel.IsRunning) && !_viewModel.IsRunning && _closeRequested)
        {
            _closeRequested = false;
            Dispatcher.BeginInvoke(new Action(Close));
        }
    }
}
