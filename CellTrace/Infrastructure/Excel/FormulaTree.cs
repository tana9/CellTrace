using ClosedXML.Parser;

namespace CellTrace.Infrastructure.Excel;

/// <summary>Parses a formula as written in a cell or a defined name into a <see cref="FormulaNode"/> tree.</summary>
internal static class FormulaTree
{
    /// <param name="offset">Where the parsed text starts in <paramref name="formula"/>: after spaces and the '='.</param>
    /// <returns>The tree, or null when the formula is empty, too long or cannot be parsed.</returns>
    public static FormulaNode? Parse(string formula, out int offset)
    {
        var leading = formula.TrimStart();
        offset = formula.Length - leading.Length;
        if (leading.StartsWith('=')) offset++;
        var text = formula[offset..].TrimEnd();
        // Excel's formula limit. Refuse malformed/oversized input instead of guessing.
        if (text.Length is 0 or > 8192) return null;
        try
        {
            return FormulaParser<FormulaNode, FormulaNode, int>.CellFormulaA1(text, 0, FormulaTreeFactory.Instance);
        }
        catch (Exception ex) when (ex is ParsingException or ArgumentException or FormatException or OverflowException)
        {
            return null;
        }
    }
}
