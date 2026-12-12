using System.Text.RegularExpressions;
using CellTrace.Domain.Workbooks;

namespace CellTrace.Application.Workbooks;

/// <summary>
/// Finds totals that may leave numbers out or count them twice: a SUM of a fixed range with numbers right after
/// the range, or between the range and the total, that it does not cover; and a SUM whose range holds a subtotal of
/// cells the range already covers. Only SUMs of fixed, fully resolved references on the same sheet are read.
/// </summary>
internal sealed partial class SumRangeReview : IFormulaReview
{
    public FormulaReviewFinding[] Find(SheetSnapshot sheet)
    {
        var cells = new Dictionary<CellPoint, CellSnapshot>();
        foreach (var cell in sheet.Cells)
            if (CellPoint.TryParse(cell.Address, out var point))
                cells[point] = cell;
        var sums = new SumCells(cells
            .Where(entry => entry.Value.Analysis?.HasStaticSumRanges == true)
            .Select(entry => new SumCell(entry.Key, entry.Value, Ranges(sheet.Name, entry.Value))));
        var findings = new List<FormulaReviewFinding>();
        foreach (var sum in sums.All)
        {
            if (DoubleCounted(sum, sums) is { Length: > 0 } subtotals)
                findings.Add(new(sum.Cell.Address, FormulaReviewKind.SumIncludesSubtotal, "", "", "", subtotals));
            else if (Uncovered(sum, cells, sums) is { } gap)
                findings.Add(gap);
        }
        return [.. findings];
    }

    /// <summary>The ranges the SUM adds up on its own sheet; none when it also reads another sheet.</summary>
    private static Range[] Ranges(string sheet, CellSnapshot cell)
    {
        var refs = cell.Analysis!.Refs;
        return refs.All(r => r.Sheet is not null && SheetNameComparison.Same(r.Sheet, sheet) && r.R1 > 0 && r.C1 > 0)
            ? [.. refs.Select(r => new Range(r.R1, r.C1, r.R2, r.C2))]
            : [];
    }

    /// <summary>The subtotals in the SUM's ranges that add up cells the ranges cover themselves.</summary>
    private static string[] DoubleCounted(SumCell sum, SumCells sums) =>
        [.. sum.Ranges
            .SelectMany(sums.Within)
            .Distinct()
            .Where(inner => inner != sum && inner.Ranges.Any(own => sum.Ranges.Any(own.Overlaps)))
            .OrderBy(inner => inner.Point.Row).ThenBy(inner => inner.Point.Column)
            .Select(inner => inner.Cell.Address)];

    /// <summary>
    /// Numbers just after a one-column or one-row range, or between it and the total, that the SUM leaves out.
    /// Before the range only the side facing the total is read, since a heading above a column can be a number.
    /// </summary>
    private static FormulaReviewFinding? Uncovered(SumCell sum, Dictionary<CellPoint, CellSnapshot> cells, SumCells sums)
    {
        if (sum.Ranges is not [var range] || range.Contains(sum.Point))
            return null;
        var vertical = range.C1 == range.C2 && range.R2 > range.R1;
        if (!vertical && !(range.R1 == range.R2 && range.C2 > range.C1))
            return null;
        var (first, last) = vertical ? (range.R1, range.R2) : (range.C1, range.C2);
        var line = vertical ? range.C1 : range.R1;
        var aligned = (vertical ? sum.Point.Column : sum.Point.Row) == line;
        var total = vertical ? sum.Point.Row : sum.Point.Column;
        CellPoint At(int position) => vertical ? new(position, line) : new(line, position);

        var after = Run(last + 1, 1);
        var before = aligned && total < first ? Run(first - 1, -1) : [];
        if (after.Count == 0 && before.Count == 0)
            return null;
        var (start, end) = (first - before.Count, last + after.Count);
        var missing = before.AsEnumerable().Reverse().Concat(after).Select(position => At(position).ToA1()).ToArray();
        return new(sum.Cell.Address, FormulaReviewKind.SumRangeGap, Widened(sum.Cell.Formula!, At(start), At(end)),
            "", "", missing);

        // The numbers in a row from a position outward, up to the total, a subtotal or anything that is not a number.
        List<int> Run(int from, int step)
        {
            var run = new List<int>();
            for (var position = from; position >= 1 && position <= (vertical ? CellPoint.MaxRow : CellPoint.MaxColumn); position += step)
            {
                var point = At(position);
                if (point == sum.Point || sums.Contains(point) || !cells.TryGetValue(point, out var cell) || !IsNumber(cell))
                    break;
                run.Add(position);
            }
            return run;
        }
    }

    private static bool IsNumber(CellSnapshot cell) =>
        cell.ValueType == CellValueType.Number && cell.Value is not null && cell.ValueState != CellValueState.MissingCache;

    /// <summary>The SUM with its one range widened, when the formula is that SUM alone; otherwise nothing to suggest.</summary>
    private static string Widened(string formula, CellPoint start, CellPoint end) =>
        SingleRangeSum().IsMatch(formula.Replace(" ", "")) ? $"=SUM({start.ToA1()}:{end.ToA1()})" : "";

    [GeneratedRegex(@"^=SUM\(\$?[A-Z]{1,3}\$?\d+:\$?[A-Z]{1,3}\$?\d+\)$", RegexOptions.IgnoreCase)]
    private static partial Regex SingleRangeSum();

    private sealed record SumCell(CellPoint Point, CellSnapshot Cell, Range[] Ranges);

    private readonly record struct Range(int R1, int C1, int R2, int C2)
    {
        public bool Contains(CellPoint point) => R1 <= point.Row && point.Row <= R2 && C1 <= point.Column && point.Column <= C2;

        public bool Overlaps(Range other) => R1 <= other.R2 && other.R1 <= R2 && C1 <= other.C2 && other.C1 <= C2;
    }

    /// <summary>The sheet's SUM cells, by column and then row, so those inside a range are found without a scan.</summary>
    private sealed class SumCells
    {
        private readonly Dictionary<CellPoint, SumCell> _byPoint;
        private readonly SortedDictionary<int, List<SumCell>> _byColumn = [];

        public SumCells(IEnumerable<SumCell> sums)
        {
            _byPoint = sums.ToDictionary(sum => sum.Point);
            foreach (var sum in _byPoint.Values)
            {
                if (!_byColumn.TryGetValue(sum.Point.Column, out var column))
                    _byColumn[sum.Point.Column] = column = [];
                column.Add(sum);
            }
            foreach (var column in _byColumn.Values)
                column.Sort((a, b) => a.Point.Row.CompareTo(b.Point.Row));
        }

        public IEnumerable<SumCell> All => _byPoint.Values;

        public bool Contains(CellPoint point) => _byPoint.ContainsKey(point);

        public IEnumerable<SumCell> Within(Range range)
        {
            foreach (var (column, sums) in _byColumn)
            {
                if (column < range.C1) continue;
                if (column > range.C2) yield break;
                var start = LowerBound(sums, range.R1);
                for (var i = start; i < sums.Count && sums[i].Point.Row <= range.R2; i++)
                    yield return sums[i];
            }
        }

        private static int LowerBound(List<SumCell> sums, int row)
        {
            var (lo, hi) = (0, sums.Count);
            while (lo < hi)
            {
                var mid = (lo + hi) / 2;
                if (sums[mid].Point.Row < row) lo = mid + 1;
                else hi = mid;
            }
            return lo;
        }
    }
}
