using System.IO;
using System.Windows;
using System.Windows.Threading;
using CellTrace.Application.Desktop;
using CellTrace.Infrastructure.Desktop;
using CellTrace.Presentation;
using CellTrace.Presentation.ViewModels;
using CellTrace.Presentation.Views;
using Microsoft.Extensions.DependencyInjection;

namespace CellTrace;

public partial class App : System.Windows.Application
{
    private ServiceProvider? _services;
    private IErrorLog? _log;

    protected override void OnStartup(StartupEventArgs e)
    {
        base.OnStartup(e);
        _services = CompositionRoot.Build(Resources, Dispatcher);
        var errorLog = _services.GetRequiredService<IErrorLog>();
        _log = errorLog;
        DispatcherUnhandledException += ShowUnexpectedError;
        AppDomain.CurrentDomain.UnhandledException += (_, args) =>
        {
            if (args.ExceptionObject is Exception error)
                errorLog.Write("終了を伴うエラー", error);
        };
        TaskScheduler.UnobservedTaskException += (_, args) =>
        {
            errorLog.Write("バックグラウンド処理のエラー", args.Exception);
            args.SetObserved();
        };

        // "Open with" and file associations pass the workbook path as the first argument.
        // Resolve it here: a running window has a different current folder.
        var startupPath = e.Args.FirstOrDefault(arg => !arg.StartsWith('-')) is { } arg ? Path.GetFullPath(arg) : null;
        var instance = _services.GetRequiredService<SingleInstance>();
        if (!instance.IsPrimary && instance.TrySendToPrimary(startupPath ?? ""))
        {
            Shutdown();
            return;
        }

        var window = _services.GetRequiredService<MainWindow>();
        var state = _services.GetRequiredService<MainWindowViewModel>();
        MainWindow = window;
        // A workbook passed on the command line ("Open with", file association, drop onto the EXE)
        // waits in the view model until the viewer is ready.
        if (startupPath is not null)
            _ = state.OpenAsync(startupPath);
        if (instance.IsPrimary)
            instance.Listen(path => Dispatcher.InvokeAsync(() => ReceiveFromOtherLaunch(window, state, path)));
        window.Show();
    }

    protected override void OnExit(ExitEventArgs e)
    {
        // Disposing the container also stops the single-instance listener.
        _services?.Dispose();
        base.OnExit(e);
    }

    /// <summary>Handles a later launch: brings the window forward and opens its workbook, if any.</summary>
    private static void ReceiveFromOtherLaunch(Window window, MainWindowViewModel state, string path)
    {
        if (!window.IsVisible)
            return;

        if (window.WindowState == WindowState.Minimized)
            window.WindowState = WindowState.Normal;
        window.Activate();
        // Windows may refuse to move a background app to the front; a brief Topmost makes it visible anyway.
        window.Topmost = true;
        window.Topmost = false;
        if (path.Length > 0)
            _ = state.OpenAsync(path);
    }

    // The viewer never writes to the workbook, so keeping the window open after a UI failure is safe.
    private void ShowUnexpectedError(object sender, DispatcherUnhandledExceptionEventArgs e)
    {
        e.Handled = true;
        _log?.Write("画面操作", e.Exception);
        var message = "予期しないエラーが発生しました。\n" + e.Exception.Message
            + "\n\n原因調査用に記録しました: " + _log?.Path
            + "\n記録の場所を開きますか？";
        var answer = MainWindow is { IsLoaded: true } owner
            ? MessageBox.Show(owner, message, "CellTrace", MessageBoxButton.YesNo, MessageBoxImage.Error, MessageBoxResult.No)
            : MessageBox.Show(message, "CellTrace", MessageBoxButton.YesNo, MessageBoxImage.Error, MessageBoxResult.No);
        if (answer == MessageBoxResult.Yes && _log is not null)
            FileExplorer.Reveal(_log.Path);
    }
}
