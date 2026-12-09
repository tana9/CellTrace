namespace CellTrace.Application.Workbooks;

internal enum WorkbookReportScope
{
    VisibleSheets,
    AllSheets,
    SelectedSheets
}

internal enum WorkbookReportFormat
{
    Static,
    Interactive
}

internal sealed record WorkbookReportOptions(
    WorkbookReportScope Scope = WorkbookReportScope.VisibleSheets,
    bool IncludeReview = false,
    string[]? SheetNames = null,
    WorkbookReportFormat Format = WorkbookReportFormat.Static);
