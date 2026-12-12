using CellTrace.Application.Viewer;
using CellTrace.Application.Workbooks;
using CellTrace.Domain.Workbooks;

namespace CellTrace.Presentation.ViewModels;

/// <summary>The questions the main window's workflows ask the user. The view shows them as dialogs.</summary>
internal interface IWorkbookDialogs
{
    /// <summary>Asks for a workbook to open. Returns null when the user cancels.</summary>
    string? PickWorkbook(string? initialDirectory);

    /// <summary>Asks which sheets to export and how. Returns null when the user cancels.</summary>
    WorkbookReportOptions? AskReportOptions(WorkbookSnapshot workbook, ReportStartCell? selectedCell);

    /// <summary>Asks where to save the report. Returns null when the user cancels.</summary>
    string? PickReportPath(string suggestedFileName);
}
