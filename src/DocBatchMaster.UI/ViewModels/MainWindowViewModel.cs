using System.Collections.ObjectModel;
using System.Diagnostics;
using System.IO;
using System.Text.Json;
using System.Windows;
using System.Windows.Threading;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using DocBatchMaster.Core;
using DocBatchMaster.Core.Files;
using DocBatchMaster.Core.Interfaces;
using DocBatchMaster.Core.Pipeline;
using DocBatchMaster.Core.Reporting;
using DocBatchMaster.Core.Settings;
using DocBatchMaster.Engines.Com;
using DocBatchMaster.Engines.Hosting;
using DocBatchMaster.Engines.Processors.DocEngine;
using DocBatchMaster.Engines.Processors.Formatting;
using DocBatchMaster.Engines.Processors.OpenXml;
using DocBatchMaster.UI;
using Microsoft.Win32;
using Serilog;
using EnginePref = DocBatchMaster.Engines.Com.EnginePreference;

namespace DocBatchMaster.UI.ViewModels;

public partial class MainWindowViewModel : ObservableObject
{
    private static readonly IReadOnlySet<string> KnownDocumentExtensions =
        new HashSet<string>(StringComparer.OrdinalIgnoreCase) { ".doc", ".docx", ".docm", ".rtf" };

    // 处理器下拉框的固定顺序（反射取到的类型顺序不保证稳定）
    private static readonly string[] ProcessorOrder =
    [
        "word.deep_replace", "word.to_pdf", "word.save_as_docx",
        "word.cleanup", "word.unify_format", "word.watermark", "word.image_width", "word.table_style",
        "openxml.fast_replace", "openxml.extract_images", "openxml.clean_metadata",
    ];

    private readonly SettingsStore _settingsStore;
    private readonly BatchPipelineExecutor _executor;
    private readonly EngineHostRouter _router;
    private readonly List<IFileProcessor> _allProcessors;
    private readonly HashSet<string> _fileKeys = new(StringComparer.OrdinalIgnoreCase);
    private readonly Queue<ResultEntryViewModel> _pendingResults = new();
    private readonly List<ResultEntryViewModel> _allResultEntries = new();
    private DispatcherTimer? _resultFlushTimer;
    private DispatcherTimer? _settingsSaveTimer;
    private bool _acceptProgress;
    private const int MaxDisplayedResults = 500;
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

    public bool IsEditingEnabled => !IsRunning;

    public string LogDirectory => App.LogDirectory;

    public MainWindowViewModel(
        SettingsStore settingsStore, IEnumerable<IFileProcessor> processors,
        BatchPipelineExecutor executor, EngineHostRouter router)
    {
        _settingsStore = settingsStore;
        _executor = executor;
        _router = router;
        _allProcessors = processors
            .OrderBy(p => IndexOfProcessor(p.Id))
            .ThenBy(p => p.Name, StringComparer.CurrentCulture)
            .ToList();
        var loaded = settingsStore.Load();

        var documents = Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments);
        if (string.IsNullOrEmpty(documents))
            documents = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "DocBatchMaster");
        _outputDirectory = string.IsNullOrWhiteSpace(loaded.OutputDirectory)
            ? Path.Combine(documents, "稿纸猫输出")
            : loaded.OutputDirectory;
        _enginePreference = loaded.Engine;
        _router.Preference = ParsePreference(_enginePreference);
        _windowWidth = loaded.WindowWidth;
        _windowHeight = loaded.WindowHeight;
        WindowMaximized = loaded.WindowMaximized;

        RebuildAvailableProcessors();
        RefreshEngineInfo();
        SaveSettings();
    }

    partial void OnOutputDirectoryChanged(string value)
    {
        // 输入路径时防抖，避免每敲一个字符都写一次 settings.json
        if (_settingsSaveTimer is null)
        {
            _settingsSaveTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(600) };
            _settingsSaveTimer.Tick += (_, _) => SaveSettings();
        }
        _settingsSaveTimer.Stop();
        _settingsSaveTimer.Start();
    }

    partial void OnEnginePreferenceChanged(string value)
    {
        _router.Preference = ParsePreference(value);
        RefreshEngineInfo();
        RebuildAvailableProcessors();
        SaveSettings();
    }

    private static EnginePref ParsePreference(string value) => value switch
    {
        "MicrosoftWord" => EnginePref.MicrosoftWord,
        "Wps" => EnginePref.Wps,
        _ => EnginePref.Auto,
    };

    private static int IndexOfProcessor(string id)
    {
        var index = Array.IndexOf(ProcessorOrder, id);
        return index >= 0 ? index : ProcessorOrder.Length;
    }

    /// <summary>没有可用文档引擎时，把文档引擎类处理器从"可添加步骤"列表里移除（路线 1 置灰/不可选），OpenXML 步骤照常列出。</summary>
    private void RebuildAvailableProcessors()
    {
        var usableEngine = _router.TryGetUsableEngine(out _, out _);
        var selected = SelectedProcessorToAdd;
        AvailableProcessors.Clear();
        foreach (var processor in _allProcessors)
        {
            if (processor is RemoteEngineProcessor && !usableEngine) continue;
            AvailableProcessors.Add(processor);
        }
        SelectedProcessorToAdd = selected is not null && AvailableProcessors.Contains(selected)
            ? selected
            : AvailableProcessors.FirstOrDefault();
    }

    /// <summary>
    /// 两家文档引擎都装了、偏好还是"自动"时，第一次使用时弹一次选择并保存为默认引擎。
    /// </summary>
    public void EnsureEngineChoice()
    {
        if (EnginePreference != "Auto") return;
        var selection = _router.GetSelection();
        if (!selection.NeedsUserChoice) return;

        var dialog = new EngineChoiceDialog();
        if (Application.Current?.MainWindow is { } owner && !ReferenceEquals(owner, dialog))
            dialog.Owner = owner;
        if (dialog.ShowDialog() == true && !string.IsNullOrWhiteSpace(dialog.SelectedPreference))
            EnginePreference = dialog.SelectedPreference;
    }

    public void SaveSettings()
    {
        _settingsSaveTimer?.Stop();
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
            var skipped = new List<(string Path, string Reason)>();
            var collected = FileCollector.Collect(
                list,
                GetAllowedExtensions(),
                excluded,
                onSourceSkipped: (path, reason) => skipped.Add((path, reason)));
            var added = 0;
            foreach (var input in collected)
            {
                if (!_fileKeys.Add(input.SourcePath)) continue;
                Files.Add(new FileEntryViewModel(input));
                added++;
            }
            foreach (var item in skipped)
                Log.Warning("跳过无法确认真实位置的源文件 {Path}：{Reason}", item.Path, item.Reason);
            var message = added > 0
                ? $"已加入 {added} 个文件，共 {Files.Count} 个"
                : "没有找到可处理的文档（或文件已在列表中）";
            if (skipped.Count > 0) message += $"；跳过 {skipped.Count} 个无法确认位置的文件";
            StatusText = message;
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
        if (enabledSteps.Any(s => s.Processor is RemoteEngineProcessor))
        {
            EnsureEngineChoice();
            if (!_router.TryGetUsableEngine(out _, out var engineReason))
            {
                StatusText = engineReason;
                return;
            }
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

        _acceptProgress = false;
        StopResultFlush();
        Results.Clear();
        _allResultEntries.Clear();
        ProgressValue = 0;
        ProgressMaximum = Math.Max(1, inputs.Count);
        IsRunning = true;
        _cancellation = new CancellationTokenSource();
        _acceptProgress = true;
        var startedAt = DateTime.Now;
        try
        {
            StatusText = $"开始处理 {inputs.Count} 个文件…";
            // 参数快照：真正独立的一批对象；开始后即使界面绑定值变化也不影响本批执行。
            var steps = enabledSteps.Select(s => new PipelineStep(s.Processor, CloneOptions(s.Options))).ToList();
            var progress = new Progress<BatchProgress>(OnProgress);
            var summary = await _executor.ExecuteBatchAsync(inputs, steps, outputRoot, progress, _cancellation.Token);

            _acceptProgress = false;
            StopResultFlush();
            _allResultEntries.Clear();
            foreach (var result in summary.Results) _allResultEntries.Add(new ResultEntryViewModel(result));
            Results.Clear();
            var firstDisplayed = Math.Max(0, _allResultEntries.Count - MaxDisplayedResults);
            for (var i = firstDisplayed; i < _allResultEntries.Count; i++) Results.Add(_allResultEntries[i]);
            if (summary.Results.Count > MaxDisplayedResults)
                Log.Information("结果共 {Count} 条，界面仅显示最近 {Max} 条（完整结果已写入报告）", summary.Results.Count, MaxDisplayedResults);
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
            _acceptProgress = false;
            StopResultFlush();
            _cancellation?.Dispose();
            _cancellation = null;
            IsRunning = false;
        }
    }

    private void OnProgress(BatchProgress progress)
    {
        if (!_acceptProgress) return;
        ProgressValue = progress.CurrentIndex;
        ProgressMaximum = progress.TotalCount;
        var entry = new ResultEntryViewModel(progress.Result);
        _allResultEntries.Add(entry);
        _pendingResults.Enqueue(entry);
        if (_resultFlushTimer is null)
        {
            _resultFlushTimer = new DispatcherTimer { Interval = TimeSpan.FromMilliseconds(100) };
            _resultFlushTimer.Tick += OnResultFlushTick;
        }
        if (!_resultFlushTimer.IsEnabled) _resultFlushTimer.Start();
        StatusText = $"{progress.CurrentIndex}/{progress.TotalCount}：{entry.RelativePath} —— {entry.OutcomeLabel}";
    }

    private void OnResultFlushTick(object? sender, EventArgs e)
    {
        if (!_acceptProgress)
        {
            StopResultFlush();
            return;
        }
        while (_pendingResults.Count > 0)
        {
            Results.Add(_pendingResults.Dequeue());
            while (Results.Count > MaxDisplayedResults) Results.RemoveAt(0);
        }
        _resultFlushTimer?.Stop();
    }

    private void StopResultFlush()
    {
        _resultFlushTimer?.Stop();
        _pendingResults.Clear();
    }

    partial void OnIsRunningChanged(bool value) => OnPropertyChanged(nameof(IsEditingEnabled));

    private static object CloneOptions(object options)
    {
        var type = options.GetType();
        var json = JsonSerializer.Serialize(options, type);
        return JsonSerializer.Deserialize(json, type)
               ?? throw new InvalidOperationException($"无法复制步骤参数：{type.Name}");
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
        var failures = _allResultEntries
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

    [RelayCommand]
    private void OpenAbout()
    {
        var window = new AboutWindow(BuildAboutText());
        if (Application.Current?.MainWindow is { } owner && !ReferenceEquals(owner, window))
            window.Owner = owner;
        window.ShowDialog();
    }

    [RelayCommand]
    private void ExportDiagnostics()
    {
        try
        {
            var dialog = new Microsoft.Win32.SaveFileDialog
            {
                Title = "导出本地诊断信息",
                Filter = "文本文件 (*.txt)|*.txt",
                FileName = $"PagePaws-诊断信息_{DateTime.Now:yyyyMMdd_HHmmss}.txt",
            };
            if (dialog.ShowDialog() != true) return;
            var directory = Path.GetDirectoryName(dialog.FileName);
            if (string.IsNullOrEmpty(directory)) return;
            var probe = EngineProbe.Detect();
            var reportDirectory = Path.Combine(Path.GetTempPath(), "PagePaws-Diag-" + Guid.NewGuid().ToString("N"));
            var report = DiagnosticReportWriter.Write(
                reportDirectory,
                typeof(App).Assembly.GetName().Version?.ToString(3) ?? "0.0.0",
                EngineInfoText,
                $"64位视图：{EngineProbeResult.NameOf(probe.Server64)}；32位视图：{EngineProbeResult.NameOf(probe.Server32)}",
                new AppSettings
                {
                    Engine = EnginePreference,
                    OutputDirectory = OutputDirectory,
                    WindowWidth = WindowWidth,
                    WindowHeight = WindowHeight,
                    WindowMaximized = WindowMaximized,
                },
                LogDirectory,
                DateTime.Now);
            File.Copy(report, dialog.FileName, overwrite: true);
            Directory.Delete(reportDirectory, recursive: true);
            StatusText = $"诊断信息已导出：{dialog.FileName}";
        }
        catch (Exception ex)
        {
            StatusText = $"导出诊断信息失败：{ex.Message}";
        }
    }

    private string BuildAboutText()
    {
        var version = typeof(App).Assembly.GetName().Version?.ToString(3) ?? "1.0.0";
        var probe = EngineProbe.Detect();
        var selection = _router.GetSelection();
        var engineLine = selection.Found
            ? $"{selection.Product}（{(selection.Bitness == EngineBitness.X64 ? "x64" : "x86")} 引擎宿主）"
            : selection.NeedsUserChoice ? "已安装多个引擎，待选择" : "未检测到文档引擎";

        return $"""
            稿纸猫 PagePaws v{version}

            == 文档引擎 ==
            64 位视图：{EngineProbeResult.NameOf(probe.Server64)}
            32 位视图：{EngineProbeResult.NameOf(probe.Server32)}
            当前选择：{engineLine}
            （Microsoft Word 通过 EngineHost.x64.exe 调用，WPS Writer 通过 EngineHost.x86.exe 调用）

            == 深度查找替换实测范围 ==
            已在 Microsoft Word 16.0（x64）与 WPS Writer 12.0（x86）实测覆盖：
            正文、表格、页眉页脚、页眉页脚里的文本框、组合形状与画布形状里的文本、
            脚注尾注、批注、奇偶页页眉；未命中时不保存文件。
            详见 docs/引擎兼容性记录.md。

            == WPS 已知限制 ==
            - 输入错误密码时当前 WPS 自动化实例会失效，宿主会自动重启；加密/损坏的 .docx 已在打开前预检拦截。
            - 真正损坏的 .doc 可能卡到 3 分钟看门狗超时，随后自动重启引擎。
            - 形状尺寸会对齐到 WPS 自身刻度（图片宽度可能有 0.25–0.75pt 级偏差）。
            - 表格样式名使用本机语言（中文版为“网格型”，代码兼容 Table Grid 等英文别名）。
            - 打开“修订”的文档时，替换会记录成修订，结果消息里会提示。
            - 极速纯文本替换（OpenXML）只改正文主部件，不含页眉页脚、脚注尾注、批注；
              加密或 .doc/.rtf 请先用“另存为 .docx”步骤。

            == 许可证清单 ==
            - 本项目稿纸猫（PagePaws）：MIT License（见仓库 LICENSE）
            - .NET 10（MIT）
            - WPF-UI 4.3.0（MIT）
            - CommunityToolkit.Mvvm 8.4.2（MIT）
            - Microsoft.Extensions.Hosting 11.0.1（MIT）
            - Serilog 4.4.2 / Serilog.Sinks.File 8.0.0（Apache-2.0）
            - DocumentFormat.OpenXml 3.5.1（MIT）
            - System.Management 11.0.1（MIT）
            - xUnit（测试用，Apache-2.0）
            - lib/interop 下的互操作程序集由本机 WPS 类型库生成，不随程序对外再分发

            == 文件位置 ==
            设置：%LocalAppData%\PagePaws\settings.json
            日志：%LocalAppData%\PagePaws\logs
            处理报告：输出目录\_报告\
            """;
    }

    private void RefreshEngineInfo()
    {
        var probe = EngineProbe.Detect();
        var selection = _router.GetSelection();
        string choice;
        if (selection.Found)
        {
            var arch = selection.Bitness == EngineBitness.X64 ? "x64" : "x86";
            choice = EngineHostLocator.Find(selection.Bitness) is null
                ? $"{selection.Product}（{arch}）：找不到引擎宿主程序 EngineHost.{arch}.exe"
                : $"{selection.Product}（经 {arch} 引擎宿主进程）";
        }
        else if (selection.NeedsUserChoice)
        {
            choice = "两家引擎都已安装，请选择默认引擎";
        }
        else
        {
            choice = "未找到可用引擎（文档引擎步骤不可用，OpenXML 步骤照常可用）";
        }

        EngineInfoText =
            $"64 位视图：{EngineProbeResult.NameOf(probe.Server64)}；32 位视图：{EngineProbeResult.NameOf(probe.Server32)}\n" +
            $"当前选择：{choice}";
    }
}
