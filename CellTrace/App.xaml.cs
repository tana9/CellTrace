using System.Windows;
using System.Windows.Threading;
using CellTrace.Application.Workbooks;
using CellTrace.Infrastructure.Excel;
using CellTrace.Infrastructure.Reports;
using CellTrace.Presentation;

namespace CellTrace;

public partial class App : System.Windows.Application
{
    protected override void OnStartup(StartupEventArgs e)
    {
        base.OnStartup(e);
        DispatcherUnhandledException += ShowUnexpectedError;
        var openWorkbook = new OpenWorkbook(new ClosedXmlWorkbookReader());
        var review = new ReviewWorkbook(new LocalFormulaReview());
        var exportReport = new ExportWorkbookReport(new HtmlWorkbookReportWriter(), review);
        // "Open with" and file associations pass the workbook path as the first argument.
        var startupPath = e.Args.FirstOrDefault(arg => !arg.StartsWith('-'));
        var window = new MainWindow(openWorkbook, exportReport, review, startupPath);
        MainWindow = window;
        window.Show();
    }

    // The viewer never writes to the workbook, so keeping the window open after a UI failure is safe.
    private void ShowUnexpectedError(object sender, DispatcherUnhandledExceptionEventArgs e)
    {
        e.Handled = true;
        var message = "予期しないエラーが発生しました。\n" + e.Exception.Message;
        if (MainWindow is { IsLoaded: true } owner)
            MessageBox.Show(owner, message, "CellTrace", MessageBoxButton.OK, MessageBoxImage.Error);
        else
            MessageBox.Show(message, "CellTrace", MessageBoxButton.OK, MessageBoxImage.Error);
    }
}
