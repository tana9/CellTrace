using System.Text;
using CellTrace.Application.Workbooks;
using CellTrace.Domain.Workbooks;
using ClosedXML.Parser;

namespace CellTrace.Infrastructure.Excel;

/// <summary>
/// Finds cells that break the pattern of the formulas directly above and below them: a different formula,
/// or a typed number where a formula is expected.
/// </summary>
internal sealed class FormulaPatternReview : IFormulaReview
{
    public FormulaReviewFinding[] Find(SheetSnapshot sheet) => Find(sheet.Name, sheet.Cells);

    internal static FormulaReviewFinding[] Find(string sheet, IEnumerable<CellSnapshot> cells)
    {
        var positions = ByPosition(cells);
        var normalized = new Dictionary<(int Row, int Column), string?>();
        var findings = new List<FormulaReviewFinding>();
        foreach (var (location, candidate) in positions)
        {
            if (Review(location, candidate) is { } finding)
                findings.Add(finding);
        }
        return [.. findings];

        // A finding when the cells above and below share a formula pattern that this cell breaks.
        FormulaReviewFinding? Review((int Row, int Column) location, CellSnapshot candidate)
        {
            var isInput = candidate.Formula is null;
            if (isInput && candidate is not { ValueType: CellValueType.Number, Value: not null, ValueState: CellValueState.Input })
                return null;
            var above = (location.Row - 1, location.Column);
            var below = (location.Row + 1, location.Column);
            if (!positions.TryGetValue(above, out var top) || !positions.TryGetValue(below, out var bottom))
                return null;
            if (NormalizeAt(above, top) is not { } pattern || NormalizeAt(below, bottom) != pattern)
                return null;
            if (!isInput && (NormalizeAt(location, candidate) is not { } actual || actual == pattern))
                return null;

            return ExpectedFormula(pattern, location.Row, location.Column) is { } expected
                ? new(candidate.Address, isInput ? FormulaReviewKind.ManualNumber : FormulaReviewKind.FormulaMismatch,
                    expected, top.Address, bottom.Address)
                : null;
        }

        string? NormalizeAt((int Row, int Column) point, CellSnapshot cell)
        {
            if (normalized.TryGetValue(point, out var saved)) return saved;
            return normalized[point] = NormalizeFormula(sheet, point.Row, point.Column, cell);
        }
    }

    /// <summary>The pattern written as an A1 formula for this cell; null when it cannot be translated reliably.</summary>
    private static string? ExpectedFormula(string pattern, int row, int column)
    {
        try
        {
            return "=" + FormulaConverter.ToA1(pattern, row, column);
        }
        catch (Exception ex) when (ex is ParsingException or ArgumentException or FormatException or InvalidOperationException)
        {
            return null;
        }
    }

    /// <summary>The cells by row and column, so a cell's neighbours above and below can be looked up.</summary>
    private static Dictionary<(int Row, int Column), CellSnapshot> ByPosition(IEnumerable<CellSnapshot> cells)
    {
        var positions = new Dictionary<(int Row, int Column), CellSnapshot>();
        foreach (var cell in cells)
        {
            if (ReferenceParser.TryParseA1(cell.Address, out var area))
                positions[(area.First.RowValue, area.First.ColumnValue)] = cell;
        }
        return positions;
    }

    private static string? NormalizeFormula(string sheet, int row, int column, CellSnapshot cell)
    {
        // Only review fixed, local patterns. Do not infer a pattern from dynamic/unsupported references.
        if (cell.Formula is not { Length: > 1 and <= 8193 } formula || cell.Analysis is not { Refs.Length: > 0, Warnings.Length: 0 } analysis
            || analysis.Refs.Any(r => r.Sheet != sheet || r.Alias is not null))
            return null;
        try
        {
            var r1c1 = FormulaConverter.ToR1C1(formula.TrimStart('='), row, column);
            return NormalizeTokenSpacing(r1c1);
        }
        catch (Exception ex) when (ex is ParsingException or ArgumentException or FormatException or InvalidOperationException)
        {
            return null;
        }
    }

    private static string NormalizeTokenSpacing(string formula)
    {
        var result = new StringBuilder(formula.Length);
        char quote = '\0';
        for (var i = 0; i < formula.Length; i++)
        {
            var character = formula[i];
            if (quote != '\0')
            {
                result.Append(character);
                if (character == quote)
                {
                    if (i + 1 < formula.Length && formula[i + 1] == quote)
                        result.Append(formula[++i]);
                    else
                        quote = '\0';
                }
            }
            else if (character is '\'' or '"')
            {
                quote = character;
                result.Append(character);
            }
            else if (!char.IsWhiteSpace(character))
            {
                result.Append(char.ToUpperInvariant(character));
            }
        }
        return result.ToString();
    }
}
