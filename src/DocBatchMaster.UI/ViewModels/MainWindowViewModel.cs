using System.Collections.ObjectModel;
using System.Diagnostics;
using System.IO;
using System.Windows;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using DocBatchMaster.Core;
using DocBatchMaster.Core.Files;
using DocBatchMaster.Core.Interfaces;
using DocBatchMaster.Core.Pipeline;
using DocBatchMaster.Core.Reporting;
using DocBatchMaster.Core.Settings;
using DocBatchMaster.Engines.Com;
using DocBatchMaster.Engines.Processors.DocEngine;
using DocBatchMaster.Engines.Processors.Formatting;
using DocBatchMaster.Engines.Processors.OpenXml;
using Microsoft.Win32;
using Serilog;
using EnginePref = DocBatchMaster.Engines.Com.EnginePreference;

namespace DocBatchMaster.UI.ViewModels;

public partial class MainWindowViewModel : ObservableObject
{
    private static readonly IReadOnlySet<string> KnownDocumentExtensions =
        new HashSet<string>(StringComparer.OrdinalIgnoreCase) { ".doc", ".docx", ".docm", ".rtf" };

    private readonly SettingsStore _settingsStore;
    private readonly BatchPipelineExecutor _executor;
    private readonly HashSet<string> _fileKeys = new(StringComparer.OrdinalIgnoreCase);
    private CancellationTokenSource? _cancellation;

    public ObservableCollection<FileEntryViewModel> Files { get; } = new();

    public ObservableCollection<StepViewModel> Steps { get; } = new();

    public ObservableCollection<IFileProcessor> AvailableProcessors { get; } = new();

    public ObservableCollection<ResultEntryViewModel> Results { get; } = new();

    public IReadOnlyList<EngineOption> EngineOptions { get; } =
    [
        new("Auto", "自动（装了哪家用哪家）"),
        new("MicrosoftWord", "Microsoft Word"),
        new("Wps", "WPS Writer"),
    ];

    [ObservableProperty] private string _outputDirectory = string.Empty;
    [ObservableProperty] private string _statusText = "就绪";
    [ObservableProperty] private string _engineInfoText = string.Empty;
    [ObservableProperty] private string _enginePreference = "Auto";
    [ObservableProperty] private IFileProcessor? _selectedProcessorToAdd;
    [ObservableProperty] private double _windowWidth = 1180;
    [ObservableProperty] private double _windowHeight = 760;
    [ObservableProperty] private double _progressValue;
    [ObservableProperty] private double _progressMaximum = 1;

    [ObservableProperty]
    [NotifyCanExecuteChangedFor(nameof(StartCommand))]
    [NotifyCanExecuteChangedFor(nameof(CancelCommand))]
    private bool _isRunning;

    public bool WindowMaximized { get; set; }

    public string LogDirectory => App.LogDirectory;

    public MainWindowViewModel(SettingsStore settingsStore, IEnumerable<IFileProcessor> processors, BatchPipelineExecutor executor)
    {
        _settingsStore = settingsStore;
        _executor = executor;
        var loaded = settingsStore.Load();

        var documents = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
        if (string.IsNullOrEmpty(documents))
            documents = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "DocBatchMaster");
        _outputDirectory = string.IsNullOrWhiteSpace(loaded.OutputDirectory)
            ? Path.Combine(documents, "DocBatchMaster输出")
            : loaded.OutputDirectory;
        _enginePreference = loaded.Engine;
        _windowWidth = loaded.WindowWidth;
        _windowHeight = loaded.WindowHeight;
        WindowMaximized = loaded.WindowMaximized;

        foreach (var processor in processors)
        {
            AvailableProcessors.Add(processor);
            SelectedProcessorToAdd ??= processor;
        }

        RefreshEngineInfo();
        SaveSettings();
    }

    partial void OnOutputDirectoryChanged(string value) => SaveSettings();

    partial void OnEnginePreferenceChanged(string value)
    {
        RefreshEngineInfo();
        SaveSettings();
    }

    public void SaveSettings()
    {
        var settings = new AppSettings
        {
            Engine = EnginePreference,
            OutputDirectory = OutputDirectory.Trim(),
            WindowWidth = WindowWidth,
            WindowHeight = WindowHeight,
            WindowMaximized = WindowMaximized,
        };
        if (!_settingsStore.Save(settings)) StatusText = "设置保存失败（请检查磁盘权限）";
    }

    public void PersistWindowState(double width, double height, bool maximized)
    {
        if (double.IsFinite(width) && width >= 600) WindowWidth = width;
        if (double.IsFinite(height) && height >= 400) WindowHeight = height;
        WindowMaximized = maximized;
        SaveSettings();
    }

    /// <summary>把拖入/选中的路径收进文件列表。文件夹递归展开并保留相对路径；~$ 锁文件被过滤。</summary>
    public void AddPaths(IEnumerable<string> paths)
    {
        var list = paths.Where(p => !string.IsNullOrWhiteSpace(p)).ToList();
        if (list.Count == 0) return;

        try
        {
            var excluded = string.IsNullOrWhiteSpace(OutputDirectory) ? null : OutputDirectory;
            var collected = FileCollector.Collect(list, GetAllowedExtensions(), excluded);
            var added = 0;
            foreach (var input in collected)
            {
                if (!_fileKeys.Add(input.SourcePath)) continue;
                Files.Add(new FileEntryViewModel(input));
                added++;
            }
            StatusText = added > 0
                ? $"已加入 {added} 个文件，共 {Files.Count} 个"
                : "没有找到可处理的文档（或文件已在列表中）";
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            StatusText = $"添加文件失败：{ex.Message}";
        }
    }

    private IReadOnlySet<string> GetAllowedExtensions()
    {
        // 还没有处理器时，先按常见的 Word 文档类型收文件，界面骨架可以正常试用。
        if (AvailableProcessors.Count == 0) return KnownDocumentExtensions;

        var extensions = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        foreach (var processor in AvailableProcessors)
        {
            foreach (var extension in processor.SupportedExtensions) extensions.Add(extension);
        }
        return extensions;
    }

    [RelayCommand]
    private void AddFiles()
    {
        var dialog = new OpenFileDialog
        {
            Multiselect = true,
            Filter = "Word 文档|*.doc;*.docx;*.docm;*.rtf|所有文件|*.*",
            Title = "选择要处理的文档",
        };
        if (dialog.ShowDialog() == true) AddPaths(dialog.FileNames);
    }

    [RelayCommand]
    private void AddFolder()
    {
        var dialog = new OpenFolderDialog { Title = "选择包含文档的文件夹" };
        if (dialog.ShowDialog() == true) AddPaths([dialog.FolderName]);
    }

    [RelayCommand]
    private void RemoveFile(FileEntryViewModel file)
    {
        if (!Files.Remove(file)) return;
        _fileKeys.Remove(file.SourcePath);
        StatusText = $"已移除，还剩 {Files.Count} 个文件";
    }

    [RelayCommand]
    private void ClearFiles()
    {
        Files.Clear();
        _fileKeys.Clear();
        StatusText = "文件列表已清空";
    }

    [RelayCommand]
    private void AddStep()
    {
        if (SelectedProcessorToAdd is not { } processor) return;
        Steps.Add(new StepViewModel(processor));
        StatusText = $"已添加步骤：{processor.Name}";
    }

    [RelayCommand]
    private void RemoveStep(StepViewModel step)
    {
        if (!Steps.Remove(step)) return;
        StatusText = $"已移除步骤：{step.Processor.Name}";
    }

    [RelayCommand]
    private void MoveStepUp(StepViewModel step)
    {
        var index = Steps.IndexOf(step);
        if (index <= 0) return;
        Steps.Move(index, index - 1);
        StatusText = $"已上移步骤：{step.Processor.Name}";
    }

    [RelayCommand]
    private void MoveStepDown(StepViewModel step)
    {
        var index = Steps.IndexOf(step);
        if (index < 0 || index >= Steps.Count - 1) return;
        Steps.Move(index, index + 1);
        StatusText = $"已下移步骤：{step.Processor.Name}";
    }

    [RelayCommand]
    private void BrowseOutput()
    {
        var dialog = new OpenFolderDialog { Title = "选择输出目录" };
        if (!string.IsNullOrWhiteSpace(OutputDirectory) && Directory.Exists(OutputDirectory))
            dialog.InitialDirectory = OutputDirectory;
        if (dialog.ShowDialog() == true) OutputDirectory = dialog.FolderName;
    }

    private bool CanStart() => !IsRunning;

    private bool CanCancel() => IsRunning;

    [RelayCommand(CanExecute = nameof(CanStart))]
    private async Task StartAsync()
    {
        var enabledSteps = Steps.Where(s => s.IsEnabled).ToList();
        if (Steps.Count == 0)
        {
            StatusText = "请先添加至少一个处理步骤";
            return;
        }
        if (enabledSteps.Count == 0)
        {
            StatusText = "请先启用至少一个处理步骤";
            return;
        }
        if (Files.Count == 0)
        {
            StatusText = "请先添加要处理的文件";
            return;
        }
        if (string.IsNullOrWhiteSpace(OutputDirectory))
        {
            StatusText = "请先选择输出目录";
            return;
        }

        // 整个批次（校验、执行、写报告）都用同一份输出目录快照；运行中用户改界面输入不影响这一批。
        var outputRoot = OutputDirectory.Trim();
        var inputs = Files.Select(f => new BatchInput(f.SourcePath, f.RelativePath)).ToList();
        if (BatchPipelineExecutor.Validate(inputs, outputRoot) is { } problem)
        {
            StatusText = problem;
            MessageBox.Show(problem, "输出目录不安全", MessageBoxButton.OK, MessageBoxImage.Warning);
            return;
        }
        foreach (var step in enabledSteps)
        {
            if (ValidateStepOptions(step.Options) is { } stepProblem)
            {
                StatusText = stepProblem;
                return;
            }
        }

        Results.Clear();
        ProgressValue = 0;
        ProgressMaximum = Math.Max(1, inputs.Count);
        IsRunning = true;
        _cancellation = new CancellationTokenSource();
        var startedAt = DateTime.Now;
        try
        {
            StatusText = $"开始处理 {inputs.Count} 个文件…";
            var steps = enabledSteps.Select(s => new PipelineStep(s.Processor, s.Options)).ToList();
            var progress = new Progress<BatchProgress>(OnProgress);
            var summary = await _executor.ExecuteBatchAsync(inputs, steps, outputRoot, progress, _cancellation.Token);

            Results.Clear();
            foreach (var result in summary.Results) Results.Add(new ResultEntryViewModel(result));
            ProgressValue = summary.Results.Count;

            var reportPath = BatchReportWriter.Write(outputRoot, summary.Results, startedAt);
            var success = summary.CountOf(FileOutcome.Success);
            var failed = summary.CountOf(FileOutcome.Failed);
            var skipped = summary.CountOf(FileOutcome.Skipped);
            var cancelled = summary.CountOf(FileOutcome.Cancelled);
            var report = Path.GetRelativePath(Path.GetFullPath(outputRoot), Path.GetFullPath(reportPath));
            StatusText = summary.WasCancelled
                ? $"已取消：完成 {success}，失败 {failed}，跳过 {skipped}，已取消 {cancelled}；报告：{report}"
                : $"处理完成：完成 {success}，失败 {failed}，跳过 {skipped}；报告：{report}";
            Log.Information("批次结束 {Status}", StatusText);
        }
        catch (Exception ex)
        {
            Log.Error(ex, "批处理失败");
            StatusText = $"处理失败：{ex.Message}";
        }
        finally
        {
            _cancellation?.Dispose();
            _cancellation = null;
            IsRunning = false;
        }
    }

    private void OnProgress(BatchProgress progress)
    {
        ProgressValue = progress.CurrentIndex;
        ProgressMaximum = progress.TotalCount;
        var entry = new ResultEntryViewModel(progress.Result);
        Results.Add(entry);
        StatusText = $"{progress.CurrentIndex}/{progress.TotalCount}：{entry.RelativePath} —— {entry.OutcomeLabel}";
    }

    private static string? ValidateStepOptions(object options) => options switch
    {
        ReplaceOptions replace when string.IsNullOrWhiteSpace(replace.FindText)
            => "「全文档深度查找替换」的查找内容不能为空",
        CleanupOptions cleanup when !cleanup.RemoveEmptyParagraphs && !cleanup.TrimEdgeSpaces && !cleanup.CollapseRepeatedSpaces
            => "「清理空段落与多余空格」至少勾选一项",
        UnifyFormatOptions format when string.IsNullOrWhiteSpace(format.FontNameFarEast)
            && string.IsNullOrWhiteSpace(format.FontNameAscii)
            && format.FontSize <= 0 && format.FirstLineIndentChars <= 0 && format.LineSpacingMultiple <= 0
            => "「统一字体与段落格式」至少设置一项要统一的格式",
        UnifyFormatOptions format when format.FontSize < 0 || format.FirstLineIndentChars < 0 || format.LineSpacingMultiple < 0
            => "「统一字体与段落格式」的字号、首行缩进和行距不能为负数",
        WatermarkOptions watermark when string.IsNullOrWhiteSpace(watermark.ImagePath) && string.IsNullOrWhiteSpace(watermark.Text)
            => "「添加文字/图片水印」水印文字不能为空，或者指定水印图片",
        WatermarkOptions watermark when !string.IsNullOrWhiteSpace(watermark.ImagePath) && !File.Exists(watermark.ImagePath.Trim())
            => "「添加文字/图片水印」指定的水印图片不存在",
        WatermarkOptions watermark when watermark.FontSize <= 0
            => "「添加文字/图片水印」水印字号必须大于 0",
        WatermarkOptions watermark when watermark.ImageWidthPercent is <= 0 or > 200
            => "「添加文字/图片水印」图片宽度百分比应在 1–200 之间",
        ImageWidthOptions image when image.WidthCm <= 0 || image.WidthCm > 200
            => "「统一图片宽度」图片宽度应在 0–200 厘米之间",
        TableStyleOptions table when string.IsNullOrWhiteSpace(table.TableStyle)
            => "「统一表格样式」表格样式名不能为空",
        OpenXmlReplaceOptions fast when string.IsNullOrWhiteSpace(fast.FindText)
            => "「极速纯文本替换（OpenXML）」的查找内容不能为空",
        ExtractImagesOptions extract when !string.IsNullOrWhiteSpace(extract.FolderSuffix)
            && extract.FolderSuffix.IndexOfAny(Path.GetInvalidFileNameChars()) >= 0
            => "「提取文档原图」的图片文件夹后缀不能包含文件名非法字符",
        CleanMetadataOptions clean when !clean.ClearCoreProperties && !clean.ClearAppProperties && !clean.RemoveCustomProperties
            => "「清理隐私元数据」至少勾选一项",
        _ => null,
    };

    [RelayCommand(CanExecute = nameof(CanCancel))]
    private void Cancel()
    {
        if (_cancellation is null) return;
        _cancellation.Cancel();
        StatusText = "正在取消…（当前文件结束后停止）";
    }

    /// <summary>关闭窗口时先取消正在跑的批次。</summary>
    public void CancelIfRunning()
    {
        try { _cancellation?.Cancel(); }
        catch (ObjectDisposedException) { /* 批次刚好结束了 */ }
    }

    [RelayCommand]
    private void CopyFailures()
    {
        var failures = Results
            .Where(r => r.Outcome == FileOutcome.Failed)
            .Select(r => $"{r.RelativePath}：{r.Message}")
            .ToList();
        if (failures.Count == 0)
        {
            StatusText = "没有失败的文件可复制";
            return;
        }
        try
        {
            Clipboard.SetText(string.Join(Environment.NewLine, failures));
            StatusText = $"已复制 {failures.Count} 条失败原因";
        }
        catch (Exception ex)
        {
            StatusText = $"复制失败：{ex.Message}";
        }
    }

    [RelayCommand]
    private void OpenOutputFolder()
    {
        try
        {
            if (string.IsNullOrWhiteSpace(OutputDirectory)) return;
            Directory.CreateDirectory(OutputDirectory);
            Process.Start(new ProcessStartInfo("explorer.exe", $"\"{OutputDirectory}\"") { UseShellExecute = true });
        }
        catch (Exception ex)
        {
            StatusText = $"打开输出文件夹失败：{ex.Message}";
        }
    }

    [RelayCommand]
    private void OpenLogFolder()
    {
        try
        {
            Directory.CreateDirectory(LogDirectory);
            Process.Start(new ProcessStartInfo("explorer.exe", $"\"{LogDirectory}\"") { UseShellExecute = true });
        }
        catch (Exception ex)
        {
            StatusText = $"打开日志文件夹失败：{ex.Message}";
        }
    }

    private void RefreshEngineInfo()
    {
        var probe = EngineProbe.Detect();
        var preference = EnginePreference switch
        {
            "MicrosoftWord" => EnginePref.MicrosoftWord,
            "Wps" => EnginePref.Wps,
            _ => EnginePref.Auto,
        };
        var selection = EngineSelector.Select(probe, preference);
        var choice = selection.Found
            ? $"{selection.Product}（{(selection.Bitness == EngineBitness.X64 ? "64 位" : "32 位")}进程）"
            : selection.NeedsUserChoice
                ? "两家引擎都已安装，请在上方选择默认引擎"
                : "未找到可用引擎";
        var inProcessEngine = EngineProbeResult.NameOf(probe.ServerForThisProcess);
        var note = selection.Found && selection.Bitness == EngineBitness.X86 && IntPtr.Size == 8
            ? "\n注意：WPS 只注册在 32 位视图，当前界面是 64 位进程内引擎，暂时调用不到它；需等第二步的 x86 引擎宿主接入。"
            : string.Empty;

        EngineInfoText =
            $"64 位视图：{EngineProbeResult.NameOf(probe.Server64)}；32 位视图：{EngineProbeResult.NameOf(probe.Server32)}\n" +
            $"本版本（64 位进程内）实际可用：{inProcessEngine}\n" +
            $"偏好选择：{choice}{note}";
    }
}
