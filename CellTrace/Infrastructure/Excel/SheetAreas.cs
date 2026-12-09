using CellTrace.Domain.Workbooks;
using ClosedXML.Parser;

namespace CellTrace.Infrastructure.Excel;

/// <summary>Turns a parsed cell or range on a named sheet into a reference to that sheet of the workbook.</summary>
internal sealed class SheetAreas(IEnumerable<string> sheetNames)
{
    private readonly Dictionary<string, string> _sheets = sheetNames.ToDictionary(s => s, StringComparer.OrdinalIgnoreCase);

    public bool Contains(string sheet) => _sheets.ContainsKey(sheet);

    /// <summary>Adds the reference, or a warning when the sheet or the bounds cannot be resolved.</summary>
    public void Add(string target, ReferenceArea area, string? alias, List<FormulaReference> refs, HashSet<string> warnings)
    {
        if (!_sheets.TryGetValue(target, out var sheet))
        {
            warnings.Add("シート名を解決できません: " + target);
            return;
        }

        var first = area.First;
        var last = area.Second;
        var wholeColumns = first.RowType == ReferenceAxisType.None;
        var wholeRows = first.ColumnType == ReferenceAxisType.None;
        var r1 = wholeColumns ? 1 : Math.Min(first.RowValue, last.RowValue);
        var r2 = wholeColumns ? 1048576 : Math.Max(first.RowValue, last.RowValue);
        var c1 = wholeRows ? 1 : Math.Min(first.ColumnValue, last.ColumnValue);
        var c2 = wholeRows ? 16384 : Math.Max(first.ColumnValue, last.ColumnValue);
        if (r1 < 1 || r2 > 1048576 || c1 < 1 || c2 > 16384)
        {
            warnings.Add("範囲を解決できない参照");
            return;
        }
        var label = area.GetDisplayStringA1().Replace("$", "", StringComparison.Ordinal);
        // Normalize a single cell's letter case and a reversed range for display and matching.
        if (!wholeColumns && !wholeRows)
            label = r1 == r2 && c1 == c2 ? Address(r1, c1) : Address(r1, c1) + ":" + Address(r2, c2);
        refs.Add(new(sheet, label, r1, r2, c1, c2, alias));
    }

    /// <summary>A cell's A1 address such as C5.</summary>
    public static string Address(int row, int column) =>
        new RowCol(ReferenceAxisType.Relative, row, ReferenceAxisType.Relative, column, ReferenceStyle.A1).GetDisplayStringA1();
}
