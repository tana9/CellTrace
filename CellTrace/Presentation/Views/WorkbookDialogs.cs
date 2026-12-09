using System.Windows;
using CellTrace.Application.Workbooks;
using CellTrace.Domain.Workbooks;
using CellTrace.Presentation.ViewModels;
using Microsoft.Win32;

namespace CellTrace.Presentation.Views;

/// <summary>Shows the main window's questions as dialogs owned by that window.</summary>
internal sealed class WorkbookDialogs(Window owner) : IWorkbookDialogs
{
    public string? PickWorkbook(string? initialDirectory)
    {
        var dialog = new OpenFileDialog
        {
            Filter = $"Excel ブック ({WorkbookFormats.Pattern})|{WorkbookFormats.Pattern}",
            Multiselect = false
        };
        if (initialDirectory is not null)
            dialog.InitialDirectory = initialDirectory;
        return dialog.ShowDialog(owner) == true ? dialog.FileName : null;
    }

    public WorkbookReportOptions? AskReportOptions(WorkbookSnapshot workbook)
    {
        var dialog = new ReportOptionsDialog(workbook) { Owner = owner };
        return dialog.ShowDialog() == true ? dialog.Options : null;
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
        return dialog.ShowDialog(owner) == true ? dialog.FileName : null;
    }
}
