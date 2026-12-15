using CellTrace.Domain.Workbooks;
using ClosedXML.Parser;

namespace CellTrace.Infrastructure.Excel;

/// <summary>Turns a parsed cell or range on a named sheet into a reference to that sheet of the workbook.</summary>
internal sealed class SheetAreas(IEnumerable<string> sheetNames)
{
    private readonly string[] _order = [.. sheetNames];
    private readonly Dictionary<string, string> _sheets = sheetNames.ToDictionary(s => s, SheetNameComparison.Comparer);

    public bool Contains(string sheet) => _sheets.ContainsKey(sheet);

    /// <summary>Adds the reference, or a warning when the sheet or the bounds cannot be resolved.</summary>
    public void Add(string target, ReferenceArea area, string? alias, List<FormulaReference> refs, HashSet<string> warnings)
    {
        if (!_sheets.TryGetValue(target, out var sheet))
        {
            warnings.Add("シート名を解決できません: " + target);
            return;
        }

        if (Bounds(area) is not { } bounds)
        {
            warnings.Add("範囲を解決できない参照");
            return;
        }
        refs.Add(new(sheet, bounds.Label, bounds.R1, bounds.R2, bounds.C1, bounds.C2, alias));
    }

    /// <summary>The area's rows and columns and its address without $; null when it does not fit on a sheet.</summary>
    public static (string Label, int R1, int R2, int C1, int C2)? Bounds(ReferenceArea area)
    {
        var first = area.First;
        var last = area.Second;
        var wholeColumns = first.RowType == ReferenceAxisType.None;
        var wholeRows = first.ColumnType == ReferenceAxisType.None;
        var r1 = wholeColumns ? 1 : Math.Min(first.RowValue, last.RowValue);
        var r2 = wholeColumns ? CellPoint.MaxRow : Math.Max(first.RowValue, last.RowValue);
        var c1 = wholeRows ? 1 : Math.Min(first.ColumnValue, last.ColumnValue);
        var c2 = wholeRows ? CellPoint.MaxColumn : Math.Max(first.ColumnValue, last.ColumnValue);
        if (r1 < 1 || r2 > CellPoint.MaxRow || c1 < 1 || c2 > CellPoint.MaxColumn)
            return null;
        var label = area.GetDisplayStringA1().Replace("$", "", StringComparison.Ordinal);
        // Normalize a single cell's letter case and a reversed range for display and matching.
        if (!wholeColumns && !wholeRows)
            label = r1 == r2 && c1 == c2 ? new CellPoint(r1, c1).ToA1() : new CellPoint(r1, c1).ToA1() + ":" + new CellPoint(r2, c2).ToA1();
        return (label, r1, r2, c1, c2);
    }

    /// <summary>
    /// Adds the same cell or range on each sheet from <paramref name="first"/> to <paramref name="last"/> in the
    /// workbook's order, as Sheet1:Sheet3!A1 reads them, each labelled with the span as written.
    /// </summary>
    public void AddSpan(string first, string last, ReferenceArea area, List<FormulaReference> refs, HashSet<string> warnings)
    {
        var from = Array.FindIndex(_order, s => SheetNameComparison.Same(s, first));
        var to = Array.FindIndex(_order, s => SheetNameComparison.Same(s, last));
        if (from < 0 || to < 0)
        {
            warnings.Add("シート名を解決できません: " + (from < 0 ? first : last));
            return;
        }
        var label = _order[from] + ":" + _order[to];
        for (var i = Math.Min(from, to); i <= Math.Max(from, to); i++)
            Add(_order[i], area, label, refs, warnings);
    }
}
