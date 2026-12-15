namespace CellTrace.Domain.Workbooks;

/// <param name="ManualCalculation">
/// Excel was set to calculate only on request when the workbook was saved, so saved results may predate their inputs.
/// </param>
/// <param name="ExternalBooks">The other workbooks the formulas refer to. A report has only their names.</param>
internal sealed record WorkbookSnapshot(
    string FileName, SheetSnapshot[] Sheets, NameSnapshot[] Names, string DefaultFontName = "Calibri", double DefaultFontSize = 11,
    bool ManualCalculation = false, ExternalBookSnapshot[]? ExternalBooks = null);

/// <summary>Another workbook the formulas refer to as [Number]. The file itself is never opened.</summary>
/// <param name="Folder">Where the file was when this workbook was saved; none when the link has only its name.</param>
/// <param name="Sheets">The values this workbook kept for the ranges its formulas refer to.</param>
internal sealed record ExternalBookSnapshot(int Number, string Name, string? Folder, ExternalSheetSnapshot[] Sheets);

/// <param name="CellsOmitted">There are more kept values than are sent, so a range's count and total are not complete.</param>
internal sealed record ExternalSheetSnapshot(string Name, CellSnapshot[] Cells, bool CellsOmitted = false);

/// <param name="CellStyles">The distinct looks of the sheet's cells; each cell names its own by index.</param>
/// <param name="DefaultRowHeight">The height in points of a row with no height of its own.</param>
/// <param name="RowHeights">The rows whose height differs from the default or that are hidden, as runs of rows.</param>
/// <param name="BlankCellsOmitted">
/// The sheet has more empty cells with a fill or borders than one sheet sends: some of them are shown plain.
/// </param>
/// <param name="FrozenRows">The rows at the top that Excel keeps in view while the sheet scrolls (Freeze Panes).</param>
/// <param name="FrozenColumns">The columns at the left that Excel keeps in view while the sheet scrolls.</param>
internal sealed record SheetSnapshot(
    string Name, CellSnapshot[] Cells, string[] MergedRanges, FormulaReviewFinding[]? ReviewFindings = null, bool IsHidden = false,
    TableSnapshot[]? Tables = null, double DefaultColumnWidth = 8.43, bool DefaultColumnWidthIsOpenXml = false,
    ColumnWidthSnapshot[]? ColumnWidths = null, CellStyleSnapshot[]? CellStyles = null,
    double DefaultRowHeight = 15, RowHeightSnapshot[]? RowHeights = null,
    StyleRunSnapshot[]? RowStyles = null, StyleRunSnapshot[]? ColumnStyles = null, bool BlankCellsOmitted = false,
    int FrozenRows = 0, int FrozenColumns = 0);

internal sealed record ColumnWidthSnapshot(int FirstColumn, int LastColumn, double Width, bool IsHidden = false);

/// <param name="Height">The rows' height in points.</param>
internal sealed record RowHeightSnapshot(int FirstRow, int LastRow, double Height, bool IsHidden = false);

/// <summary>
/// Whole rows or columns formatted in Excel, from First to Last, with the number of their look in the sheet's cell
/// styles. An empty cell in them shows that look: its row's when the row has one, otherwise its column's.
/// </summary>
internal sealed record StyleRunSnapshot(int First, int Last, int Style);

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
