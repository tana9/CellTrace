using ClosedXML.Excel;

namespace CellTrace.Infrastructure.Excel;

/// <summary>
/// The colours a sheet's table styles give the cells of its tables: the header row, the stripes of the data rows,
/// and the totals row. A table style is not saved on its cells, so a reader of cell formats alone sees none. A custom
/// style saved in the workbook wins over a built-in style of the same name.
/// </summary>
internal sealed class ExcelTableStyles
{
    private readonly IStyledTable[] _tables;

    public ExcelTableStyles(IXLWorksheet sheet, IReadOnlyDictionary<string, CustomTableStyle>? custom = null)
    {
        _tables = [.. sheet.Tables.Select(table => Styled(table, custom)).OfType<IStyledTable>()];
    }

    private static IStyledTable? Styled(IXLTable table, IReadOnlyDictionary<string, CustomTableStyle>? custom) =>
        table.Theme?.Name is { } name && custom?.GetValueOrDefault(name) is { } own ? new CustomStyledTable(table, own)
        : BuiltInTableStyles.For(table);

    /// <summary>The cells of the styled tables, including empty ones, which show the table's stripes too.</summary>
    public IEnumerable<IXLCell> Cells() => _tables.SelectMany(table => table.Table.AsRange().Cells());

    /// <summary>The table style's look for the cell; none outside a styled table.</summary>
    public TableCellLook? For(IXLCell cell)
    {
        var row = cell.Address.RowNumber;
        var column = cell.Address.ColumnNumber;
        foreach (var styled in _tables)
        {
            var address = styled.Table.RangeAddress;
            if (row < address.FirstAddress.RowNumber || row > address.LastAddress.RowNumber
                || column < address.FirstAddress.ColumnNumber || column > address.LastAddress.ColumnNumber)
                continue;
            return styled.Look(row, column);
        }
        return null;
    }
}

/// <summary>A table with a style, and what that style gives each of its cells.</summary>
internal interface IStyledTable
{
    IXLTable Table { get; }
    TableCellLook Look(int row, int column);
}

/// <summary>What a table style gives one cell: its fill and text colour, none where it leaves them, and bold.</summary>
internal sealed record TableCellLook(XLColor? Fill, XLColor? FontColor, bool Bold);
