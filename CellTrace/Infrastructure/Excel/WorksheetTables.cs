using CellTrace.Domain.Workbooks;
using ClosedXML.Excel;

namespace CellTrace.Infrastructure.Excel;

/// <summary>Reads a worksheet's Excel tables: where each one is and the data range of each column.</summary>
internal static class WorksheetTables
{
    /// <summary>The sheet's tables; null when it has none.</summary>
    public static TableSnapshot[]? Read(IXLWorksheet sheet)
    {
        var tables = new List<TableSnapshot>();
        foreach (var table in sheet.Tables)
        {
            if (ReadTable(sheet, table) is { } snapshot)
                tables.Add(snapshot);
        }
        return tables.Count == 0 ? null : [.. tables];
    }

    private static TableSnapshot? ReadTable(IXLWorksheet sheet, IXLTable table)
    {
        var address = table.RangeAddress;
        var columns = ReadColumns(sheet, table);
        return columns.Length == 0
            ? null
            : new TableSnapshot(table.Name, columns, address.FirstAddress.RowNumber, address.LastAddress.RowNumber,
                address.FirstAddress.ColumnNumber, table.ShowHeaderRow, table.ShowTotalsRow);
    }

    /// <summary>Each column's name and its data rows, without the header and totals rows.</summary>
    private static TableColumnSnapshot[] ReadColumns(IXLWorksheet sheet, IXLTable table)
    {
        var address = table.RangeAddress;
        var first = address.FirstAddress.RowNumber + (table.ShowHeaderRow ? 1 : 0);
        var last = address.LastAddress.RowNumber - (table.ShowTotalsRow ? 1 : 0);
        return [.. table.Fields.Select((field, offset) =>
        {
            var column = address.FirstAddress.ColumnNumber + offset;
            var range = last >= first ? sheet.Range(first, column, last, column).RangeAddress.ToString() : null;
            return new TableColumnSnapshot(field.Name, range);
        })];
    }
}
