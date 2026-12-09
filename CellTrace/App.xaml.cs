using System.IO;
using System.Windows;
using System.Windows.Threading;
using CellTrace.Application.Workbooks;
using CellTrace.Infrastructure.Desktop;
using CellTrace.Infrastructure.Excel;
using CellTrace.Infrastructure.Reports;
using CellTrace.Presentation;

namespace CellTrace;

public partial class App : System.Windows.Application
{
    private SingleInstance? instance;

    protected override void OnStartup(StartupEventArgs e)
    {
        base.OnStartup(e);
        DispatcherUnhandledException += ShowUnexpectedError;
        AppDomain.CurrentDomain.UnhandledException += (_, args) =>
        {
            if (args.ExceptionObject is Exception error)
                ErrorLog.Default.Write("終了を伴うエラー", error);
        };
        TaskScheduler.UnobservedTaskException += (_, args) =>
        {
            ErrorLog.Default.Write("バックグラウンド処理のエラー", args.Exception);
            args.SetObserved();
        };

        // "Open with" and file associations pass the workbook path as the first argument.
        // Resolve it here: a running window has a different current folder.
        var startupPath = e.Args.FirstOrDefault(arg => !arg.StartsWith('-')) is { } arg ? Path.GetFullPath(arg) : null;
        instance = SingleInstance.Start();
        if (!instance.IsPrimary && instance.TrySendToPrimary(startupPath ?? ""))
        {
            Shutdown();
            return;
        }

        var openWorkbook = new OpenWorkbook(new ClosedXmlWorkbookReader());
        var review = new ReviewWorkbook(new LocalFormulaReview());
        var exportReport = new ExportWorkbookReport(new HtmlWorkbookReportWriter(), review);
        var services = new DesktopServices(RecentWorkbooks.Default, ErrorLog.Default, WorkbookFileWatcher.Default,
            WindowPlacementFile.Default);
        var (window, state) = MainWindowComposition.Create(this, openWorkbook, exportReport, review, services);
        MainWindow = window;
        // A workbook passed on the command line ("Open with", file association, drop onto the EXE)
        // waits in the view model until the viewer is ready.
        if (startupPath is not null)
            _ = state.OpenAsync(startupPath);
        if (instance.IsPrimary)
            instance.Listen(path => Dispatcher.InvokeAsync(() => MainWindowComposition.ReceiveFromOtherLaunch(window, state, path)));
        window.Show();
    }

    protected override void OnExit(ExitEventArgs e)
    {
        instance?.Dispose();
        base.OnExit(e);
    }

    // The viewer never writes to the workbook, so keeping the window open after a UI failure is safe.
    private void ShowUnexpectedError(object sender, DispatcherUnhandledExceptionEventArgs e)
    {
        e.Handled = true;
        ErrorLog.Default.Write("画面操作", e.Exception);
        var message = "予期しないエラーが発生しました。\n" + e.Exception.Message
            + "\n\n原因調査用に記録しました: " + ErrorLog.Default.Path
            + "\n記録の場所を開きますか？";
        var answer = MainWindow is { IsLoaded: true } owner
            ? MessageBox.Show(owner, message, "CellTrace", MessageBoxButton.YesNo, MessageBoxImage.Error, MessageBoxResult.No)
            : MessageBox.Show(message, "CellTrace", MessageBoxButton.YesNo, MessageBoxImage.Error, MessageBoxResult.No);
        if (answer == MessageBoxResult.Yes)
            FileExplorer.Reveal(ErrorLog.Default.Path);
    }
}
