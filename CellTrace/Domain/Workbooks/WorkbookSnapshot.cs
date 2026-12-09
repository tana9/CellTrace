namespace CellTrace.Domain.Workbooks;

internal sealed record WorkbookSnapshot(string FileName, SheetSnapshot[] Sheets, NameSnapshot[] Names);

internal sealed record SheetSnapshot(
    string Name, CellSnapshot[] Cells, string[] MergedRanges, FormulaReviewFinding[]? ReviewFindings = null, bool IsHidden = false,
    TableSnapshot[]? Tables = null);

internal sealed record TableSnapshot(string Name, TableColumnSnapshot[] Columns,
    int FirstRow, int LastRow, int FirstColumn, bool HasHeader, bool HasTotals);
internal sealed record TableColumnSnapshot(string Name, string? Address);

internal sealed record NameSnapshot(string Name, string? SheetScope, string RefersTo);
