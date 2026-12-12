namespace CellTrace.Domain.Workbooks;

internal sealed record WorkbookSnapshot(
    string FileName, SheetSnapshot[] Sheets, NameSnapshot[] Names, string DefaultFontName = "Calibri", double DefaultFontSize = 11);

/// <param name="CellStyles">The distinct looks of the sheet's cells; each cell names its own by index.</param>
internal sealed record SheetSnapshot(
    string Name, CellSnapshot[] Cells, string[] MergedRanges, FormulaReviewFinding[]? ReviewFindings = null, bool IsHidden = false,
    TableSnapshot[]? Tables = null, double DefaultColumnWidth = 8.43, bool DefaultColumnWidthIsOpenXml = false,
    ColumnWidthSnapshot[]? ColumnWidths = null, CellStyleSnapshot[]? CellStyles = null);

internal sealed record ColumnWidthSnapshot(int FirstColumn, int LastColumn, double Width, bool IsHidden = false);

// The table's geometry is read through methods: properties would be sent to the viewer as well.
internal sealed record TableSnapshot(string Name, TableColumnSnapshot[] Columns,
    int FirstRow, int LastRow, int FirstColumn, bool HasHeader, bool HasTotals)
{
    public int LastColumn() => FirstColumn + Columns.Length - 1;

    /// <summary>The rows between the header row and the totals row.</summary>
    public (int First, int Last) DataRows() => (FirstRow + (HasHeader ? 1 : 0), LastRow - (HasTotals ? 1 : 0));

    public bool Contains(CellPoint cell) =>
        FirstRow <= cell.Row && cell.Row <= LastRow && FirstColumn <= cell.Column && cell.Column <= LastColumn();
}
internal sealed record TableColumnSnapshot(string Name, string? Address);

internal sealed record NameSnapshot(string Name, string? SheetScope, string RefersTo);
