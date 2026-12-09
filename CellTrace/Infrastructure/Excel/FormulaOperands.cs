using System.Globalization;
using CellTrace.Domain.Workbooks;
using ClosedXML.Parser;

namespace CellTrace.Infrastructure.Excel;

/// <summary>
/// The parts of a formula's text the viewer replaces with a value or turns into a link, built from the
/// references the analysis resolved for them.
/// </summary>
internal static class FormulaOperands
{
    /// <summary>A single cell or a numeric constant the viewer may show as its value; null for anything else.</summary>
    public static FormulaOperand? Substitute(string formula, int offset, SymbolRange span, FormulaReference reference,
        bool acceptsText)
    {
        var start = offset + span.Start;
        var length = span.Length;
        if (start < 0 || length <= 0 || start + length > formula.Length
            || formula.AsSpan(start, length).Contains(':'))
        {
            return null;
        }
        if (reference.Literal is { } literal
            && double.TryParse(literal, NumberStyles.Float, CultureInfo.InvariantCulture, out var number)
            && double.IsFinite(number))
        {
            return new(start, length, null, null, literal);
        }
        return reference.Sheet is not null && reference.R1 == reference.R2 && reference.C1 == reference.C2
            ? new(start, length, reference.Sheet, SheetAreas.Address(reference.R1, reference.C1), null, acceptsText)
            : null;
    }

    /// <summary>
    /// A cell or range kept as written and linked to its top-left cell; a range also carries its bounds so the
    /// viewer can mark all of it. Whole rows or columns (A:A, 3:5) have no cell to go to and are left out.
    /// </summary>
    public static FormulaOperand? ReferenceLink(string formula, int offset, SymbolRange span, FormulaReference reference)
    {
        var start = offset + span.Start;
        if (reference.Sheet is null || start < 0 || span.Length <= 0 || start + span.Length > formula.Length)
            return null;
        var text = formula.AsSpan(start, span.Length);
        // The address follows the last '!'; a sheet name cannot contain ':'.
        var cells = text[(text.LastIndexOf('!') + 1)..];
        var colon = cells.IndexOf(':');
        var written = colon < 0
            ? CellAddress(cells) is not null
            : CellAddress(cells[..colon]) is not null && CellAddress(cells[(colon + 1)..]) is not null;
        if (!written)
            return null;
        var single = reference.R1 == reference.R2 && reference.C1 == reference.C2;
        return new(start, span.Length, reference.Sheet, SheetAreas.Address(reference.R1, reference.C1), null,
            LinkOnly: true, Range: single ? null : reference.Addr);
    }

    /// <summary>
    /// A defined name (SalesAmounts) or a table column (SalesDetails[小計]) kept as written and linked to the
    /// top-left cell of the range it resolved to. Constants and whole rows or columns are left out.
    /// </summary>
    public static FormulaOperand? NamedLink(string formula, int offset, SymbolRange span, FormulaReference reference)
    {
        var start = offset + span.Start;
        if (reference.Sheet is null || reference.Literal is not null
            || start < 0 || span.Length <= 0 || start + span.Length > formula.Length
            || (reference.R1 == 1 && reference.R2 == 1048576) || (reference.C1 == 1 && reference.C2 == 16384))
            return null;
        var single = reference.R1 == reference.R2 && reference.C1 == reference.C2;
        return new(start, span.Length, reference.Sheet, SheetAreas.Address(reference.R1, reference.C1), null,
            LinkOnly: true, Range: single ? null : reference.Addr);
    }

    /// <summary>
    /// INDIRECT with an A1-style address built from text, numbers and single cells joined with &amp;.
    /// Anything else (R1C1 style, other functions in the address) is left for the viewer to show as written.
    /// </summary>
    public static FormulaOperand? Indirect(string formula, int offset, FormulaNode node, string sheet, bool acceptsText,
        SheetAreas areas)
    {
        if (!string.Equals(ExcelFunctions.ShortName(node.Text!), "INDIRECT", StringComparison.OrdinalIgnoreCase)
            || node.Children is not { Count: 1 or 2 } args
            || (args.Count == 2 && args[1] is not { Kind: FormulaNodeKind.Literal, Text: "TRUE" }))
            return null;
        var start = offset + node.Span.Start;
        if (start < 0 || node.Span.Length <= 0 || start + node.Span.Length > formula.Length)
            return null;
        var parts = new List<IndirectPart>();
        return CollectIndirectParts(args[0], sheet, parts, areas) && parts.Count <= 16
            ? new(start, node.Span.Length, null, null, null, acceptsText, Indirect: parts)
            : null;
    }

    private static bool CollectIndirectParts(FormulaNode node, string sheet, List<IndirectPart> parts, SheetAreas areas)
    {
        switch (node)
        {
            case { Kind: FormulaNodeKind.Literal, Text: { } text } when text is not ("TRUE" or "FALSE"):
                parts.Add(new(Text: text.StartsWith('"') ? text[1..] : text));
                return true;
            case { Kind: FormulaNodeKind.ComparisonOrJoin, Text: "&", Children: [var left, var right] }:
                return CollectIndirectParts(left, sheet, parts, areas) && CollectIndirectParts(right, sheet, parts, areas);
            case { Kind: FormulaNodeKind.Reference }:
                var found = new List<FormulaReference>();
                areas.Add(node.Sheet ?? sheet, node.Area, null, found, []);
                if (found is not [{ Sheet: { } target } cell] || cell.R1 != cell.R2 || cell.C1 != cell.C2)
                    return false;
                parts.Add(new(Sheet: target, Address: SheetAreas.Address(cell.R1, cell.C1)));
                return true;
            default:
                return false;
        }
    }

    private static string? CellAddress(ReadOnlySpan<char> text)
    {
        var plain = text.ToString().Replace("$", "", StringComparison.Ordinal).ToUpperInvariant();
        var letters = plain.TakeWhile(char.IsAsciiLetter).Count();
        return letters is >= 1 and <= 3 && plain.Length > letters && plain[letters..].All(char.IsAsciiDigit)
            && int.TryParse(plain[letters..], NumberStyles.None, CultureInfo.InvariantCulture, out var row)
            && row is >= 1 and <= 1048576
            ? plain
            : null;
    }
}
