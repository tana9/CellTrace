using CellTrace.Domain.Workbooks;

namespace CellTrace.Infrastructure.Excel;

/// <summary>
/// Describes an IF's condition so the viewer can test it against the saved values: comparisons of cells and
/// constants, AND/OR/NOT of such tests, ISBLANK/ISNUMBER/ISTEXT of a cell, or a single value used as TRUE/FALSE.
/// Anything else (arithmetic, most functions) is left undescribed. Nothing is calculated here.
/// </summary>
internal static class IfConditions
{
    private static readonly HashSet<string> Comparisons = ["=", "<>", "<", ">", "<=", ">="];
    private static readonly HashSet<string> TypeTests = [with(StringComparer.OrdinalIgnoreCase), "ISBLANK", "ISNUMBER", "ISTEXT"];

    /// <summary>The test, or null when part of the condition is something the viewer cannot test.</summary>
    public static IfTest? Describe(FormulaNode node, Func<FormulaNode, FormulaReference?> resolve)
    {
        if (node is { Kind: FormulaNodeKind.ComparisonOrJoin, Text: { } op, Children: [var left, var right] })
            return Comparisons.Contains(op) && Value(left, resolve) is { } a && Value(right, resolve) is { } b
                ? new(op, Values: [a, b])
                : null;
        if (node is { Kind: FormulaNodeKind.Function, Children: { } args })
        {
            var name = ExcelFunctions.ShortName(node.Text!).ToUpperInvariant();
            if (name is "AND" or "OR" && args.Count > 0 || name == "NOT" && args.Count == 1)
            {
                var tests = args.Select(arg => Describe(arg, resolve)).ToArray();
                return tests.All(test => test is not null) ? new(name, Tests: tests!) : null;
            }
            if (TypeTests.Contains(name))
                return args is [var arg] && Value(arg, resolve) is { } value ? new(name, Values: [value]) : null;
        }
        return Value(node, resolve) is { } single ? new("VALUE", Values: [single]) : null;
    }

    /// <summary>
    /// A constant, one cell, or a lookup call; null for a range or anything calculated. Another workbook's cell is
    /// given as a constant, the value kept for it, since the viewer has no such cell to read.
    /// </summary>
    internal static LookupArgument? Value(FormulaNode node, Func<FormulaNode, FormulaReference?> resolve) =>
        FormulaLookups.Argument(node, resolve) switch
        {
            { Literal: not null } literal => literal,
            { Reference: { } r } cell when r.R1 == r.R2 && r.C1 == r.C2 => cell,
            { Call: not null } call => call,
            _ => null
        };
}
