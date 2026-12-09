using System.Windows;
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
        var openWorkbook = new OpenWorkbook(new ClosedXmlWorkbookReader());
        var review = new ReviewWorkbook(new LocalFormulaReview());
        var exportReport = new ExportWorkbookReport(new HtmlWorkbookReportWriter(), review);
        var window = new MainWindow(openWorkbook, exportReport, review);
        MainWindow = window;
        window.Show();
    }
}
