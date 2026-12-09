namespace CellTrace.Application.Workbooks;

internal enum WorkbookReportScope
{
    VisibleSheets,
    AllSheets,
    SelectedSheets
}

internal sealed record WorkbookReportOptions(
    WorkbookReportScope Scope = WorkbookReportScope.VisibleSheets,
    bool IncludeReview = false,
    string[]? SheetNames = null);
