using System.IO;
using System.Text;
using System.Windows;
using System.Windows.Threading;
using DocBatchMaster.Core.Interfaces;
using DocBatchMaster.Core.Pipeline;
using DocBatchMaster.Core.Settings;
using DocBatchMaster.Core.Templates;
using DocBatchMaster.Engines.Com;
using DocBatchMaster.Engines.Hosting;
using DocBatchMaster.UI.ViewModels;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Hosting;
using Serilog;

namespace DocBatchMaster.UI;

public partial class App : Application
{
    private IHost? _host;

    public static string LogDirectory { get; } =
        Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "PagePaws", "logs");

    protected override void OnStartup(StartupEventArgs e)
    {
        base.OnStartup(e);

        ConfigureLogging();
        DispatcherUnhandledException += OnDispatcherUnhandledException;
        AppDomain.CurrentDomain.UnhandledException += OnDomainUnhandledException;
        TaskScheduler.UnobservedTaskException += OnUnobservedTaskException;

        try
        {
            Log.Information("应用启动");
            _host = BuildHost();
            _host.Start();
            ValidateParameterTemplates(_host.Services);

            // 没有处理器时 AvailableProcessors 为空，界面照常启动
            var window = _host.Services.GetRequiredService<MainWindow>();
            MainWindow = window;
            window.Show();
        }
        catch (Exception ex)
        {
            Log.Fatal(ex, "应用启动失败");
            MessageBox.Show(
                $"程序启动失败：{ex.Message}\n\n日志目录：{LogDirectory}",
                "稿纸猫",
                MessageBoxButton.OK,
                MessageBoxImage.Error);
            Shutdown(1);
        }
    }

    private static IHost BuildHost()
    {
        return new HostBuilder()
            .ConfigureServices(services =>
            {
                services.AddSingleton(new SettingsStore());
                services.AddSingleton<WordComHost>();
                services.AddSingleton<BatchPipelineExecutor>();
                services.AddSingleton<EngineHostRouter>(_ =>
        {
            // 大批量文档引擎处理是单线程 CPU 密集的 COM 自动化：按 CPU 核数自动开并行引擎通道，
            // 不需要用户选择；DBM_ENGINE_LANES 仅作诊断/覆盖用（1 = 串行）。
            var lanes = int.TryParse(Environment.GetEnvironmentVariable("DBM_ENGINE_LANES"), out var overrideLanes)
                ? Math.Clamp(overrideLanes, 1, 8)
                : EngineHostRouter.AutoLanes;
            return new EngineHostRouter { Lanes = lanes };
        });

                // 处理器自动注册：新增一个实现了 IFileProcessor 的类就会被发现，这里不用改。
                // 需要 WordComHost 的文档引擎处理器在界面进程里只当作"元数据来源"，
                // 真正执行时通过 RemoteEngineProcessor 走 EngineHost 进程（x64→Word，x86→WPS）。
                var processorAssembly = typeof(WordComHost).Assembly;
                var wordHostType = typeof(WordComHost);
                foreach (var type in processorAssembly.GetTypes().Where(t =>
                             t is { IsAbstract: false, IsInterface: false } && typeof(IFileProcessor).IsAssignableFrom(t)))
                {
                    if (type == typeof(RemoteEngineProcessor)) continue;    // 它是代理，不是具体处理器
                    if (type.GetConstructor(new[] { wordHostType }) is not null)
                    {
                        services.AddSingleton(typeof(IFileProcessor), services =>
                            new RemoteEngineProcessor(
                                (IFileProcessor)ActivatorUtilities.CreateInstance(services, type),
                                services.GetRequiredService<EngineHostRouter>()));
                    }
                    else
                    {
                        services.AddSingleton(typeof(IFileProcessor), type);
                    }
                }

                services.AddSingleton<MainWindowViewModel>();
                services.AddSingleton<MainWindow>();
            })
            .Build();
    }

    /// <summary>启动时校验：每个处理器的参数类型都要有对应的 DataTemplate，漏配的写进日志。</summary>
    private static void ValidateParameterTemplates(IServiceProvider services)
    {
        var processors = services.GetServices<IFileProcessor>().ToList();
        var templateTypes = CollectTemplateTypes();
        TemplateCatalog.Validate(processors, templateTypes, warning => Log.Warning("{Warning}", warning));
        Log.Information("启动校验：处理器 {ProcessorCount} 个，参数模板类型 {TemplateCount} 个", processors.Count, templateTypes.Count);
    }

    /// <summary>
    /// 只读取自己的 OptionsTemplates.xaml——WPF-UI 的主题资源字典有主题依赖，不能在启动时直接枚举它的值。
    /// </summary>
    internal static HashSet<Type> CollectTemplateTypes()
    {
        var result = new HashSet<Type>();
        try
        {
            var dictionary = new ResourceDictionary
            {
                Source = new Uri("Resources/OptionsTemplates.xaml", UriKind.Relative),
            };
            foreach (var value in dictionary.Values)
            {
                if (value is DataTemplate { DataType: Type type }) result.Add(type);
            }
        }
        catch (Exception ex)
        {
            Log.Warning(ex, "读取参数模板字典失败");
        }
        return result;
    }

    private static void ConfigureLogging()
    {
        Directory.CreateDirectory(LogDirectory);
        Log.Logger = new LoggerConfiguration()
            .MinimumLevel.Debug()
            .WriteTo.File(
                Path.Combine(LogDirectory, "log-.txt"),
                rollingInterval: RollingInterval.Day,
                retainedFileCountLimit: 14,
                encoding: Encoding.UTF8)
            .CreateLogger();
    }

    private void OnDispatcherUnhandledException(object sender, DispatcherUnhandledExceptionEventArgs e)
    {
        Log.Error(e.Exception, "界面线程未处理异常");
        try
        {
            MessageBox.Show(
                $"程序遇到未处理的错误：{e.Exception.Message}\n\n详细信息已写入日志：\n{LogDirectory}",
                "稿纸猫",
                MessageBoxButton.OK,
                MessageBoxImage.Error);
        }
        catch (Exception ex)
        {
            Log.Error(ex, "显示错误提示失败");
        }
        e.Handled = true;   // 不闪退
    }

    private void OnDomainUnhandledException(object sender, UnhandledExceptionEventArgs e)
    {
        var exception = e.ExceptionObject as Exception;
        Log.Fatal(exception, "非界面线程未处理异常（IsTerminating={IsTerminating}）", e.IsTerminating);
        if (!e.IsTerminating) return;
        try
        {
            Dispatcher.Invoke(() => MessageBox.Show(
                $"程序遇到未处理的错误：{exception?.Message ?? "未知错误"}\n\n日志目录：{LogDirectory}",
                "稿纸猫",
                MessageBoxButton.OK,
                MessageBoxImage.Error));
        }
        catch (Exception ex)
        {
            Log.Error(ex, "非界面线程异常提示失败");
        }
    }

    private void OnUnobservedTaskException(object? sender, UnobservedTaskExceptionEventArgs e)
    {
        e.SetObserved();
        Log.Error(e.Exception, "未观察到的后台任务异常");
    }

    protected override void OnExit(ExitEventArgs e)
    {
        try
        {
            if (_host is not null)
            {
                // 先取消批次、再释放引擎，顺序不能反
                var viewModel = _host.Services.GetService<MainWindowViewModel>();
                viewModel?.CancelIfRunning();
                viewModel?.SaveSettings();
                _host.Services.GetService<EngineHostRouter>()?.Dispose();
                _host.Services.GetService<WordComHost>()?.Dispose();
                _host.StopAsync(TimeSpan.FromSeconds(5)).GetAwaiter().GetResult();
                _host.Dispose();
            }
        }
        catch (Exception ex)
        {
            Log.Error(ex, "退出清理失败");
        }

        Log.Information("应用退出");
        Log.CloseAndFlush();
        base.OnExit(e);
    }
}
