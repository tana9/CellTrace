using ClosedXML.Excel;
using TableStyleValues = DocumentFormat.OpenXml.Spreadsheet.TableStyleValues;

namespace CellTrace.Infrastructure.Excel;

/// <summary>
/// A table in a custom style read from the workbook: each part of the style that covers the cell goes over the one
/// before, in Excel's order from the whole table to stripes, the first and last columns, the header and the totals.
/// </summary>
internal sealed record CustomStyledTable(IXLTable Table, CustomTableStyle Style) : IStyledTable
{
    public TableCellLook Look(int row, int column)
    {
        XLColor? fill = null, font = null;
        var bold = false;
        foreach (var part in Parts(row, column))
        {
            if (Style.Parts.GetValueOrDefault(part) is not { Format: var format })
                continue;
            fill = Color(format.Fill) ?? fill;
            font = Color(format.FontColor) ?? font;
            bold = format.Bold ?? bold;
        }
        return new(fill, font, bold);
    }

    /// <summary>The parts of the style that cover the cell, the one drawn last at the end.</summary>
    private List<TableStyleValues> Parts(int row, int column)
    {
        var address = Table.RangeAddress;
        var (top, bottom) = (address.FirstAddress.RowNumber, address.LastAddress.RowNumber);
        var (left, right) = (address.FirstAddress.ColumnNumber, address.LastAddress.ColumnNumber);
        var header = Table.ShowHeaderRow && row == top;
        var totals = Table.ShowTotalsRow && row == bottom;
        var parts = new List<TableStyleValues> { TableStyleValues.WholeTable };
        if (!header && !totals)
        {
            if (Table.ShowColumnStripes)
                parts.Add(Stripe(column - left, TableStyleValues.FirstColumnStripe, TableStyleValues.SecondColumnStripe));
            if (Table.ShowRowStripes)
                parts.Add(Stripe(row - top - (Table.ShowHeaderRow ? 1 : 0), TableStyleValues.FirstRowStripe, TableStyleValues.SecondRowStripe));
        }
        if (Table.EmphasizeFirstColumn && column == left) parts.Add(TableStyleValues.FirstColumn);
        if (Table.EmphasizeLastColumn && column == right) parts.Add(TableStyleValues.LastColumn);
        if (header) parts.Add(TableStyleValues.HeaderRow);
        if (totals) parts.Add(TableStyleValues.TotalRow);
        return parts;
    }

    /// <summary>Which stripe a row or column takes, counting each stripe's size from the first data row or column.</summary>
    private TableStyleValues Stripe(int offset, TableStyleValues first, TableStyleValues second)
    {
        var (firstSize, secondSize) = (Style.Parts.GetValueOrDefault(first)?.Size ?? 1, Style.Parts.GetValueOrDefault(second)?.Size ?? 1);
        return offset % (firstSize + secondSize) < firstSize ? first : second;
    }

    private static XLColor? Color(GradientStopColor? colour) =>
        colour is null ? null
        : colour.Theme is { } theme ? XLColor.FromTheme((XLThemeColor)theme, colour.Tint)
        : colour.Argb is { Length: 8 } argb ? XLColor.FromHtml("#" + argb)
        : colour.Indexed is { } index ? XLColor.FromIndex((int)index)
        : null;
}
