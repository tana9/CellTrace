using ClosedXML.Parser;

namespace CellTrace.Infrastructure.Excel;

/// <summary>
/// Reads Table[@Column] (this row's cell of a column) from the formula text: the parser reports it as a column
/// whose name starts with @.
/// </summary>
internal static class ThisRowShorthand
{
    /// <summary>Returns the node as a this-row reference when it is written as [@Column]; other nodes are returned unchanged.</summary>
    public static FormulaNode Normalize(string formula, int offset, FormulaNode node)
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

        if (ColumnStart(formula.AsSpan(start, end - start)) is not { } columnStart)
            return node;

        // The parser's span stops before the closing bracket of an escaped name such as [@[Unit Price]].
        var columnToken = formula.AsSpan(start + columnStart, end - start - columnStart);
        if (columnToken.StartsWith("[", StringComparison.Ordinal) && !columnToken.EndsWith("]]", StringComparison.Ordinal)
            && end < formula.Length && formula[end] == ']')
        {
            end++;
            columnToken = formula.AsSpan(start + columnStart, end - start - columnStart);
        }

        if (ColumnName(columnToken) is not { } column)
            return node with { StructuredArea = StructuredReferenceArea.ThisRow, FirstColumn = "" };
        return node with
        {
            StructuredArea = StructuredReferenceArea.ThisRow,
            FirstColumn = column,
            LastColumn = column,
            Span = new SymbolRange(node.Span.Start, end - offset)
        };
    }

    /// <summary>Where the column part begins, just after "[@"; null when the token has no "[@".</summary>
    private static int? ColumnStart(ReadOnlySpan<char> token)
    {
        var bracket = token.IndexOf('[');
        return bracket >= 0 && token[bracket..].StartsWith("[@", StringComparison.Ordinal) ? bracket + 2 : null;
    }

    /// <summary>The column name after "[@", as Column] or [Column]]; null when it is not a single plain name.</summary>
    private static string? ColumnName(ReadOnlySpan<char> token)
    {
        if (token.StartsWith("[", StringComparison.Ordinal) && token.EndsWith("]]", StringComparison.Ordinal))
            token = token[1..^2];
        else if (token.EndsWith("]", StringComparison.Ordinal))
            token = token[..^1];
        else
            return null;

        return token.IsEmpty || token.Contains('[') || token.Contains(']') ? null : token.ToString();
    }
}
