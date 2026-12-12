using CellTrace.Domain.Workbooks;
using ClosedXML.Parser;

namespace CellTrace.Infrastructure.Excel;

/// <summary>Turns a structured table reference into the cells it covers; returns why when it cannot.</summary>
internal sealed class StructuredTableReferenceResolver(IEnumerable<(string Sheet, TableSnapshot Table)> tables)
{
    private readonly ILookup<string, (string Sheet, TableSnapshot Table)> _byName =
        tables.ToLookup(entry => entry.Table.Name, StringComparer.OrdinalIgnoreCase);
    private readonly ILookup<string, (string Sheet, TableSnapshot Table)> _bySheet =
        tables.ToLookup(entry => entry.Sheet, SheetNameComparison.Comparer);

    public string? Resolve(FormulaNode node, string formulaSheet, string? formulaAddress, out string sheet, out ReferenceArea area)
    {
        sheet = "";
        area = default;
        if (node.StructuredArea == StructuredReferenceArea.ThisRow)
            return ResolveThisRow(node, formulaSheet, formulaAddress, out sheet, out area);

        if (node.StructuredArea is not
            (StructuredReferenceArea.None or StructuredReferenceArea.Data or StructuredReferenceArea.Headers
                or StructuredReferenceArea.Totals or StructuredReferenceArea.All))
            return "このテーブルの構造化参照は未対応";

        string tableSheet;
        TableSnapshot table;
        if (node.Text is { } tableName)
        {
            var candidates = _byName[tableName];
            if (candidates.Count() != 1)
                return "テーブルを特定できません: " + tableName;
            (tableSheet, table) = candidates.First();
        }
        // Inside a table Excel writes a column of the same table without its name, as in a totals row's
        // =SUBTOTAL(109,[金額]).
        else if (!CellPoint.TryParse(formulaAddress, out var formulaCell)
            || OwnTable(formulaSheet, formulaCell, out tableSheet, out table) is not null)
            return "テーブル名のない構造化参照の参照先テーブルを特定できません";
        else
            tableName = table.Name;
        if (!TryColumns(table, node.FirstColumn, node.LastColumn, out var left, out var right))
            return "テーブルの列を特定できません: " + tableName;

        var (top, bottom) = Rows(table, node.StructuredArea);
        if (top <= 0 || bottom < top)
            return MissingRows(node.StructuredArea) + ": " + tableName;

        sheet = tableSheet;
        area = new ReferenceArea(Point(new(top, left)), Point(new(bottom, right)));
        return null;
    }

    private string? ResolveThisRow(FormulaNode node, string formulaSheet, string? formulaAddress,
        out string sheet, out ReferenceArea area)
    {
        sheet = "";
        area = default;
        if (!CellPoint.TryParse(formulaAddress, out var formulaCell))
            return "同じ行の参照を解決するには数式のセル番地が必要です";

        var row = formulaCell.Row;
        if (ThisRowTable(node.Text, formulaSheet, formulaCell, out var tableSheet, out var table) is { } missing)
            return missing;

        var (firstDataRow, lastDataRow) = table.DataRows();
        if (row < firstDataRow || row > lastDataRow)
            return "数式の行はテーブルのデータ行ではありません: " + table.Name;
        if (!TryColumns(table, node.FirstColumn, node.LastColumn, out var left, out var right))
            return "テーブルの列を特定できません: " + table.Name;

        sheet = tableSheet;
        area = new ReferenceArea(Point(new(row, left)), Point(new(row, right)));
        return null;
    }

    /// <summary>
    /// The one table a this-row reference points at: the named table on the formula's sheet, or the table holding
    /// the formula cell when no name is written. Returns why it cannot be found, or null.
    /// </summary>
    private string? ThisRowTable(string? tableName, string formulaSheet, CellPoint formulaCell,
        out string sheet, out TableSnapshot table)
    {
        sheet = "";
        table = default!;
        if (tableName is null)
            return OwnTable(formulaSheet, formulaCell, out sheet, out table) is null
                ? null
                : "同じ行の参照先テーブルをこのシートで特定できません";
        var matching = _byName[tableName].Where(entry => SheetNameComparison.Same(entry.Sheet, formulaSheet));
        using var candidates = matching.GetEnumerator();
        if (!candidates.MoveNext())
            return "同じ行の参照先テーブルをこのシートで特定できません";
        (sheet, table) = candidates.Current;
        return candidates.MoveNext() ? "同じ行の参照先テーブルを一意に特定できません" : null;
    }

    /// <summary>The one table on the sheet that holds the formula cell; returns why it cannot be found, or null.</summary>
    private string? OwnTable(string formulaSheet, CellPoint formulaCell, out string sheet, out TableSnapshot table)
    {
        sheet = "";
        table = default!;
        var holding = _bySheet[formulaSheet].Where(entry => entry.Table.Contains(formulaCell)).Take(2).ToArray();
        if (holding.Length != 1)
            return holding.Length == 0 ? "数式のセルはテーブルの中にありません" : "数式のセルを含むテーブルを一意に特定できません";
        (sheet, table) = holding[0];
        return null;
    }

    /// <summary>The rows an area of the table covers; (0, 0) when the table has no such row.</summary>
    private static (int Top, int Bottom) Rows(TableSnapshot table, StructuredReferenceArea area) => area switch
    {
        StructuredReferenceArea.All => (table.FirstRow, table.LastRow),
        StructuredReferenceArea.Headers when table.HasHeader => (table.FirstRow, table.FirstRow),
        StructuredReferenceArea.Totals when table.HasTotals => (table.LastRow, table.LastRow),
        StructuredReferenceArea.Headers or StructuredReferenceArea.Totals => (0, 0),
        _ => table.DataRows()
    };


    private static string MissingRows(StructuredReferenceArea area) => area switch
    {
        StructuredReferenceArea.Headers => "見出し行なし",
        StructuredReferenceArea.Totals => "集計行なし",
        _ => "データ行なし"
    };


    private static bool TryColumns(TableSnapshot table, string? first, string? last, out int left, out int right)
    {
        left = table.FirstColumn;
        right = table.LastColumn();
        if (first is null)
            return last is null && right >= left;

        var firstIndex = FindColumn(table, first);
        var lastIndex = last is null ? firstIndex : FindColumn(table, last);
        if (firstIndex < 0 || lastIndex < 0)
            return false;
        left = table.FirstColumn + Math.Min(firstIndex, lastIndex);
        right = table.FirstColumn + Math.Max(firstIndex, lastIndex);
        return true;
    }

    private static int FindColumn(TableSnapshot table, string name) =>
        Array.FindIndex(table.Columns, column => string.Equals(column.Name, name, StringComparison.OrdinalIgnoreCase));

    private static RowCol Point(CellPoint cell) =>
        new(ReferenceAxisType.Absolute, cell.Row, ReferenceAxisType.Absolute, cell.Column, ReferenceStyle.A1);
}
