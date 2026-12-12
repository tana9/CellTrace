using System.Windows;
using CellTrace.Application.Viewer;
using CellTrace.Application.Workbooks;
using CellTrace.Domain.Workbooks;
using CellTrace.Presentation.ViewModels;
using Microsoft.Win32;

namespace CellTrace.Presentation.Views;

/// <summary>Shows the main window's questions as dialogs owned by the app's main window.</summary>
internal sealed class WorkbookDialogs : IWorkbookDialogs
{
    private static Window? Owner => System.Windows.Application.Current?.MainWindow;

    public string? PickWorkbook(string? initialDirectory)
    {
        var dialog = new OpenFileDialog
        {
            Filter = $"Excel ブック ({WorkbookFormats.Pattern})|{WorkbookFormats.Pattern}",
            Multiselect = false
        };
        if (initialDirectory is not null)
            dialog.InitialDirectory = initialDirectory;
        return dialog.ShowDialog(Owner) == true ? dialog.FileName : null;
    }

    public WorkbookReportOptions? AskReportOptions(WorkbookSnapshot workbook, ReportStartCell? selectedCell)
    {
        var options = new ReportOptionsViewModel(workbook, selectedCell);
        var dialog = new ReportOptionsDialog { Owner = Owner, DataContext = options };
        return dialog.ShowDialog() == true ? options.BuildOptions() : null;
    }

    public string? PickReportPath(string suggestedFileName)
    {
        var dialog = new SaveFileDialog
        {
            Title = "HTMLレポートの保存先を選ぶ",
            Filter = "HTML レポート (*.html)|*.html",
            DefaultExt = ".html",
            AddExtension = true,
            OverwritePrompt = true,
            FileName = suggestedFileName
        };
        return dialog.ShowDialog(Owner) == true ? dialog.FileName : null;
    }
}
