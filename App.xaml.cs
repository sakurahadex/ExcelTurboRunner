using System.Diagnostics;
using System.IO;
using System.Windows;
using System.Windows.Threading;
using ExcelTurboRunner.Core.Interop;
using ExcelTurboRunner.UI;

namespace ExcelTurboRunner;

public partial class App : Application
{
    internal JobObjectManager WorkerJob { get; } = new();
    private MainViewModel? _model;
    private int _failed;

    protected override void OnStartup(StartupEventArgs e)
    {
        DispatcherUnhandledException += DispatcherFailure;
        AppDomain.CurrentDomain.UnhandledException += DomainFailure;
        TaskScheduler.UnobservedTaskException += UnobservedFailure;
        LocalizationService.Instance.Initialize();
        try { VbomRegistryScope.Recover(); }
        catch (Exception error)
        {
            MessageBox.Show(LocalizationService.Get("RecoveryFailed") + Environment.NewLine + error.Message,
                "ExcelTurboRunner v1.0", MessageBoxButton.OK, MessageBoxImage.Warning);
        }
        base.OnStartup(e);
        _model = new MainViewModel(WorkerJob);
        MainWindow = new MainWindow(_model);
        MainWindow.Show();
        if (e.Args.Length == 1) _ = _model.LoadAsync(e.Args[0]);
    }

    private void DispatcherFailure(object sender, DispatcherUnhandledExceptionEventArgs e)
    {
        e.Handled = true;
        if (Interlocked.Exchange(ref _failed, 1) != 0) return;
        WorkerJob.Dispose();
        LogError(e.Exception);
        MessageBox.Show(LocalizationService.Get("Fatal") + "\n" + Core.Engine.ExceptionDetails.Describe(e.Exception),
            "ExcelTurboRunner", MessageBoxButton.OK, MessageBoxImage.Error);
        Shutdown(1);
    }

    private void DomainFailure(object sender, UnhandledExceptionEventArgs e)
    {
        WorkerJob.Dispose();
        LogError(e.ExceptionObject);
    }

    private void UnobservedFailure(object? sender, UnobservedTaskExceptionEventArgs e)
    {
        e.SetObserved();
        LogError(e.Exception);
        if (!Dispatcher.HasShutdownStarted)
            Dispatcher.BeginInvoke(() => _model?.Write(Core.Engine.ExceptionDetails.Describe(e.Exception), "错误"));
    }

    private static void LogError(object error)
    {
        try
        {
            string folder = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "ExcelTurboRunner");
            Directory.CreateDirectory(folder);
            File.AppendAllText(Path.Combine(folder, "errors.log"), $"{DateTime.Now:O} {error}\n");
        }
        catch (Exception ex) { Trace.TraceError(ex.ToString()); }
    }

    protected override void OnExit(ExitEventArgs e)
    {
        try
        {
            // 系统注销和显式 Shutdown 可能跳过窗口异步关闭流程。
            _model?.DisposeAsync().AsTask().Wait(TimeSpan.FromSeconds(2));
        }
        catch (Exception ex) { LogError(ex); }
        finally
        {
            WorkerJob.Dispose();
            DispatcherUnhandledException -= DispatcherFailure;
            AppDomain.CurrentDomain.UnhandledException -= DomainFailure;
            TaskScheduler.UnobservedTaskException -= UnobservedFailure;
            base.OnExit(e);
        }
    }
}
