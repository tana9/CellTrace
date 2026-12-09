using CellTrace.Domain.Workbooks;
using ClosedXML.Parser;

namespace CellTrace.Infrastructure.Excel;

internal sealed class StructuredTableReferenceResolver(IEnumerable<(string Sheet, TableSnapshot Table)> tables)
{
    private readonly ILookup<string, (string Sheet, TableSnapshot Table)> _byName =
        tables.ToLookup(entry => entry.Table.Name, StringComparer.OrdinalIgnoreCase);
    private readonly ILookup<string, (string Sheet, TableSnapshot Table)> _bySheet =
        tables.ToLookup(entry => entry.Sheet, StringComparer.OrdinalIgnoreCase);

    public string? Resolve(FormulaNode node, string formulaSheet, string? formulaAddress, out string sheet, out ReferenceArea area)
    {
        sheet = "";
        area = default;
        if (node.StructuredArea == StructuredReferenceArea.ThisRow)
            return ResolveThisRow(node, formulaSheet, formulaAddress, out sheet, out area);

        if (node.Text is not { } tableName || node.StructuredArea is not
            (StructuredReferenceArea.None or StructuredReferenceArea.Data or StructuredReferenceArea.Headers
                or StructuredReferenceArea.Totals or StructuredReferenceArea.All))
            return "このテーブルの構造化参照は未対応";

        var candidates = _byName[tableName];
        if (candidates.Count() != 1)
            return "テーブルを特定できません: " + tableName;

        var (tableSheet, table) = candidates.First();
        if (!TryColumns(table, node.FirstColumn, node.LastColumn, out var left, out var right))
            return "テーブルの列を特定できません: " + tableName;

        var (top, bottom) = node.StructuredArea switch
        {
            StructuredReferenceArea.All => (table.FirstRow, table.LastRow),
            StructuredReferenceArea.Headers when table.HasHeader => (table.FirstRow, table.FirstRow),
            StructuredReferenceArea.Totals when table.HasTotals => (table.LastRow, table.LastRow),
            StructuredReferenceArea.Headers or StructuredReferenceArea.Totals => (0, 0),
            _ => (table.FirstRow + (table.HasHeader ? 1 : 0), table.LastRow - (table.HasTotals ? 1 : 0))
        };
        if (top <= 0 || bottom < top)
        {
            var reason = node.StructuredArea switch
            {
                StructuredReferenceArea.Headers => "見出し行なし",
                StructuredReferenceArea.Totals => "集計行なし",
                _ => "データ行なし"
            };
            return reason + ": " + tableName;
        }

        sheet = tableSheet;
        area = new ReferenceArea(Point(top, left), Point(bottom, right));
        return null;
    }

    private string? ResolveThisRow(FormulaNode node, string formulaSheet, string? formulaAddress,
        out string sheet, out ReferenceArea area)
    {
        sheet = "";
        area = default;
        if (formulaAddress is null || !ReferenceParser.TryParseA1(formulaAddress, out var anchor) || !anchor.First.Equals(anchor.Second))
            return "同じ行の参照を解決するには数式のセル番地が必要です";

        var row = anchor.First.RowValue;
        var column = anchor.First.ColumnValue;
        var local = node.Text is null;
        var matching = local
            ? _bySheet[formulaSheet].Where(entry => ContainsCell(entry.Table, row, column))
            : _byName[node.Text!].Where(entry => string.Equals(entry.Sheet, formulaSheet, StringComparison.OrdinalIgnoreCase));
        using var candidates = matching.GetEnumerator();
        if (!candidates.MoveNext())
            return "同じ行の参照先テーブルをこのシートで特定できません";
        var (tableSheet, table) = candidates.Current;
        if (candidates.MoveNext())
            return "同じ行の参照先テーブルを一意に特定できません";

        var firstDataRow = table.FirstRow + (table.HasHeader ? 1 : 0);
        var lastDataRow = table.LastRow - (table.HasTotals ? 1 : 0);
        if (row < firstDataRow || row > lastDataRow)
            return "数式の行はテーブルのデータ行ではありません: " + table.Name;
        if (!TryColumns(table, node.FirstColumn, node.LastColumn, out var left, out var right))
            return "テーブルの列を特定できません: " + table.Name;

        sheet = tableSheet;
        area = new ReferenceArea(Point(row, left), Point(row, right));
        return null;
    }

    /// <summary>
    /// Reads Table[@Column] (this row's cell of a column) from the formula text: the parser reports it as a column
    /// whose name starts with @. Other nodes are returned unchanged.
    /// </summary>
    internal static FormulaNode NormalizeThisRowShorthand(string formula, int offset, FormulaNode node)
    {
        if (node.StructuredArea != StructuredReferenceArea.None || node.FirstColumn is not { } first
            || !first.StartsWith('@'))
            return node;

        // The parser represents [@Column] as a column whose name starts with @.
        // Check the source token so an escaped literal column such as ['@Column] is not mistaken for a row selector.
        var start = offset + node.Span.Start;
        var end = start + node.Span.Length;
        if (start < 0 || end <= start || end > formula.Length)
            return node;

        var token = formula.AsSpan(start, end - start);
        var bracket = token.IndexOf('[');
        if (bracket < 0 || !token[bracket..].StartsWith("[@", StringComparison.Ordinal))
            return node;

        var columnToken = token[(bracket + 2)..];
        if (columnToken.StartsWith("[", StringComparison.Ordinal) && !columnToken.EndsWith("]]", StringComparison.Ordinal)
            && end < formula.Length && formula[end] == ']')
        {
            end++;
            columnToken = formula.AsSpan(start + bracket + 2, end - start - bracket - 2);
        }
        if (columnToken.StartsWith("[", StringComparison.Ordinal) && columnToken.EndsWith("]]", StringComparison.Ordinal))
            columnToken = columnToken[1..^2];
        else if (columnToken.EndsWith("]", StringComparison.Ordinal))
            columnToken = columnToken[..^1];
        else
            return node with { StructuredArea = StructuredReferenceArea.ThisRow, FirstColumn = "" };

        if (columnToken.IsEmpty || columnToken.Contains('[') || columnToken.Contains(']'))
            return node with { StructuredArea = StructuredReferenceArea.ThisRow, FirstColumn = "" };
        var column = columnToken.ToString();
        return node with
        {
            StructuredArea = StructuredReferenceArea.ThisRow,
            FirstColumn = column,
            LastColumn = column,
            Span = new SymbolRange(node.Span.Start, end - offset)
        };
    }

    private static bool ContainsCell(TableSnapshot table, int row, int column) =>
        table.FirstRow <= row && row <= table.LastRow &&
        table.FirstColumn <= column && column < table.FirstColumn + table.Columns.Length;

    private static bool TryColumns(TableSnapshot table, string? first, string? last, out int left, out int right)
    {
        left = table.FirstColumn;
        right = left + table.Columns.Length - 1;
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

    private static RowCol Point(int row, int column) =>
        new(ReferenceAxisType.Absolute, row, ReferenceAxisType.Absolute, column, ReferenceStyle.A1);
}
