using CellTrace.Application.Viewer;

namespace CellTrace.Application.Workbooks;

internal enum WorkbookReportScope
{
    VisibleSheets,
    AllSheets,
    SelectedSheets
}

/// <param name="StartCell">
/// The cell the report opens on, with its reference tree shown, so that the path from it to the figures it rests on
/// is the first thing a reader sees. None opens the first sheet as the app does.
/// </param>
internal sealed record WorkbookReportOptions(
    WorkbookReportScope Scope = WorkbookReportScope.VisibleSheets,
    bool IncludeReview = false,
    string[]? SheetNames = null,
    ReportStartCell? StartCell = null);
