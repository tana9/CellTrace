using System.Globalization;
using CellTrace.Domain.Workbooks;
using ClosedXML.Parser;

namespace CellTrace.Infrastructure.Excel;

internal sealed class FormulaReferenceAnalyzer(IEnumerable<string> sheetNames, IEnumerable<NameSnapshot> definedNames,
    IEnumerable<(string Sheet, TableSnapshot Table)>? tables = null)
{
    private const string ParseWarning = "数式を解析できませんでした";
    private const string ConditionalAdvisory = "分岐によっては使われない参照を含みます";

    private static readonly HashSet<string> DynamicFunctions =
    [
        with(StringComparer.OrdinalIgnoreCase),
        "INDIRECT", "OFFSET", "INDEX", "CHOOSE", "LET", "LAMBDA"
    ];
    private static readonly HashSet<string> ConditionalFunctions =
    [
        with(StringComparer.OrdinalIgnoreCase),
        "IF", "IFS", "IFERROR", "IFNA", "SWITCH"
    ];
    // Functions that only use their arguments' values, so a cell can be shown as its value without changing
    // the meaning. Left out on purpose: functions that use the reference itself (ROW, COLUMN, OFFSET, INDEX,
    // CELL) or want a range where a single cell is written (COUNTIF, SUMIF, VLOOKUP, MATCH...).
    private static readonly HashSet<string> ValueFunctions =
    [
        with(StringComparer.OrdinalIgnoreCase),
        // Math and statistics
        "SUM", "AVERAGE", "MIN", "MAX", "MEDIAN", "PRODUCT", "SUMSQ", "ABS", "SIGN",
        "ROUND", "ROUNDUP", "ROUNDDOWN", "INT", "TRUNC", "MROUND", "EVEN", "ODD",
        "CEILING", "CEILING.MATH", "CEILING.PRECISE", "FLOOR", "FLOOR.MATH", "FLOOR.PRECISE",
        "MOD", "QUOTIENT", "POWER", "SQRT", "EXP", "LN", "LOG", "LOG10", "FACT", "GCD", "LCM",
        "COMBIN", "PERMUT", "PI", "RADIANS", "DEGREES", "SIN", "COS", "TAN", "ASIN", "ACOS", "ATAN", "ATAN2",
        // Dates and times
        "DATE", "TIME", "YEAR", "MONTH", "DAY", "HOUR", "MINUTE", "SECOND", "WEEKDAY", "EDATE", "EOMONTH",
        "DAYS", "DATEDIF", "YEARFRAC",
        // Logical, conditional and checks
        "IF", "IFS", "IFERROR", "IFNA", "SWITCH", "AND", "OR", "NOT", "XOR",
        "ISNUMBER", "ISTEXT", "ISNONTEXT", "ISLOGICAL", "ISERROR", "ISERR", "ISNA", "ISEVEN", "ISODD",
        // Text
        "LEFT", "RIGHT", "MID", "LEN", "TEXT", "VALUE", "NUMBERVALUE", "CONCAT", "CONCATENATE", "TRIM",
        "UPPER", "LOWER", "PROPER", "REPT", "SUBSTITUTE", "REPLACE", "FIND", "SEARCH", "EXACT", "FIXED",
        "ASC", "JIS"
    ];
    // Functions whose arguments are read as text, so a text or TRUE/FALSE value is shown there as well.
    private static readonly HashSet<string> TextFunctions =
    [
        with(StringComparer.OrdinalIgnoreCase),
        "LEFT", "RIGHT", "MID", "LEN", "TEXT", "VALUE", "NUMBERVALUE", "CONCAT", "CONCATENATE", "TRIM",
        "UPPER", "LOWER", "PROPER", "REPT", "SUBSTITUTE", "REPLACE", "FIND", "SEARCH", "EXACT", "FIXED",
        "ASC", "JIS", "ISNUMBER", "ISTEXT", "ISNONTEXT", "ISLOGICAL", "ISERROR", "ISERR", "ISNA",
        "AND", "OR", "NOT", "XOR"
    ];
    private readonly Dictionary<string, string> _sheets = sheetNames.ToDictionary(s => s, StringComparer.OrdinalIgnoreCase);
    private readonly ILookup<string, NameSnapshot> _names = definedNames.ToLookup(n => n.Name, StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<NameSnapshot, FormulaNode?> _parsedNames = [];
    private readonly StructuredTableReferenceResolver _tableResolver = new(tables ?? []);

    public FormulaAnalysis Analyze(string formula, string sheet, string? formulaAddress = null)
    {
        var root = Parse(formula, out var offset);
        if (root is null)
        {
            return new([], [ParseWarning], UnresolvedReferences: [ParseWarning]);
        }

        var references = new List<FormulaReference>();
        var warnings = new HashSet<string>(StringComparer.Ordinal);
        var conditional = false;
        var operands = new List<FormulaOperand>();
        var stack = new Stack<(FormulaNode Node, bool CanSubstitute, bool AcceptsText)>();
        // "=A1" on its own shows A1's value whatever its type.
        stack.Push((root, true, true));
        while (stack.TryPop(out var entry))
        {
            var (node, canSubstitute, acceptsText) = entry;
            var oldCount = references.Count;
            switch (node.Kind)
            {
                case FormulaNodeKind.Reference:
                    AddArea(node.Sheet ?? sheet, node.Area, null, references, warnings);
                    break;
                case FormulaNodeKind.Name:
                    AddName(node.Text!, node.Sheet ?? sheet, references, warnings);
                    break;
                case FormulaNodeKind.StructuredColumn:
                    node = NormalizeThisRowShorthand(formula, offset, node);
                    if (_tableResolver.Resolve(node, sheet, formulaAddress, out var tableSheet, out var tableArea) is not { } issue)
                    {
                        var start = offset + node.Span.Start;
                        var end = start + node.Span.Length;
                        var label = start >= 0 && end > start && end <= formula.Length
                            ? formula[start..end]
                            : $"{node.Text}[{node.FirstColumn}]";
                        AddArea(tableSheet, tableArea, label, references, warnings);
                    }
                    else
                        warnings.Add(issue);

                    // Only same-row single-cell references can be shown as scalar values.
                    canSubstitute &= node.StructuredArea == StructuredReferenceArea.ThisRow;
                    break;
                case FormulaNodeKind.Function:
                    if (IndirectOperand(formula, offset, node, sheet, acceptsText) is { } indirect)
                        operands.Add(indirect with { LinkOnly = !canSubstitute });
                    conditional |= CheckFunction(node.Text!, warnings);
                    canSubstitute &= ValueFunctions.Contains(ShortFunctionName(node.Text!));
                    break;
                case FormulaNodeKind.Unsupported:
                    warnings.Add(node.Text!);
                    canSubstitute = false;
                    break;
            }
            if (references.Count == oldCount + 1)
            {
                // Where a value can stand in, show it; anywhere else (a range, VLOOKUP's table, ROW's argument)
                // keep the reference as written but still link it to its cell.
                if (canSubstitute && TryCreateOperand(formula, offset, node.Span, references[^1], acceptsText) is { } operand)
                    operands.Add(operand);
                else if (node.Kind == FormulaNodeKind.Reference
                    && ReferenceLink(formula, offset, node.Span, references[^1]) is { } link)
                    operands.Add(link);
                else if (node.Kind is FormulaNodeKind.Name or FormulaNodeKind.StructuredColumn
                    && NamedLink(formula, offset, node.Span, references[^1]) is { } named)
                    operands.Add(named);
            }
            if (node.Children is { } children)
            {
                // Text is meaningful only directly under a comparison, a join or a conditional function;
                // inside SUM or arithmetic a text value would change what the formula means.
                var childrenAcceptText = node.Kind == FormulaNodeKind.ComparisonOrJoin
                    || (node.Kind == FormulaNodeKind.Function
                        && ShortFunctionName(node.Text!) is var name
                        && (ConditionalFunctions.Contains(name) || TextFunctions.Contains(name)));
                for (var i = children.Count - 1; i >= 0; i--)
                    stack.Push((children[i], canSubstitute, childrenAcceptText));
            }
        }

        var isStaticSum = root.Kind == FormulaNodeKind.Function
            && string.Equals(root.Text, "SUM", StringComparison.OrdinalIgnoreCase)
            && root.Children is { Count: > 0 } arguments
            && arguments.All(arg => arg.Kind is FormulaNodeKind.Reference or FormulaNodeKind.Name
                || (arg.Kind == FormulaNodeKind.StructuredColumn
                    && NormalizeThisRowShorthand(formula, offset, arg).StructuredArea is StructuredReferenceArea.None or StructuredReferenceArea.Data))
            && warnings.Count == 0
            && references.Count == arguments.Count
            && references.All(reference => reference.Sheet is not null && reference.Literal is null);

        var unresolved = warnings.Count == 0 ? null : warnings.ToArray();
        if (conditional)
            warnings.Add(ConditionalAdvisory);
        return new([.. references.Distinct()], [.. warnings], operands.Count == 0 ? null : [.. operands],
            isStaticSum, unresolved);
    }

    /// <summary>
    /// INDIRECT with an A1-style address built from text, numbers and single cells joined with &amp;.
    /// Anything else (R1C1 style, other functions in the address) is left for the viewer to show as written.
    /// </summary>
    private FormulaOperand? IndirectOperand(string formula, int offset, FormulaNode node, string sheet, bool acceptsText)
    {
        if (!string.Equals(ShortFunctionName(node.Text!), "INDIRECT", StringComparison.OrdinalIgnoreCase)
            || node.Children is not { Count: 1 or 2 } args
            || (args.Count == 2 && args[1] is not { Kind: FormulaNodeKind.Literal, Text: "TRUE" }))
            return null;
        var start = offset + node.Span.Start;
        if (start < 0 || node.Span.Length <= 0 || start + node.Span.Length > formula.Length)
            return null;
        var parts = new List<IndirectPart>();
        return CollectIndirectParts(args[0], sheet, parts) && parts.Count <= 16
            ? new(start, node.Span.Length, null, null, null, acceptsText, Indirect: parts)
            : null;
    }

    private bool CollectIndirectParts(FormulaNode node, string sheet, List<IndirectPart> parts)
    {
        switch (node)
        {
            case { Kind: FormulaNodeKind.Literal, Text: { } text } when text is not ("TRUE" or "FALSE"):
                parts.Add(new(Text: text.StartsWith('"') ? text[1..] : text));
                return true;
            case { Kind: FormulaNodeKind.ComparisonOrJoin, Text: "&", Children: [var left, var right] }:
                return CollectIndirectParts(left, sheet, parts) && CollectIndirectParts(right, sheet, parts);
            case { Kind: FormulaNodeKind.Reference }:
                var found = new List<FormulaReference>();
                AddArea(node.Sheet ?? sheet, node.Area, null, found, []);
                if (found is not [{ Sheet: { } target } cell] || cell.R1 != cell.R2 || cell.C1 != cell.C2)
                    return false;
                parts.Add(new(Sheet: target, Address: Address(cell.R1, cell.C1)));
                return true;
            default:
                return false;
        }
    }

    private static FormulaNode NormalizeThisRowShorthand(string formula, int offset, FormulaNode node)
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

    /// <summary>
    /// A cell or range kept as written and linked to its top-left cell; a range also carries its bounds so the
    /// viewer can mark all of it. Whole rows or columns (A:A, 3:5) have no cell to go to and are left out.
    /// </summary>
    private static FormulaOperand? ReferenceLink(string formula, int offset, SymbolRange span, FormulaReference reference)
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
        return new(start, span.Length, reference.Sheet, Address(reference.R1, reference.C1), null,
            LinkOnly: true, Range: single ? null : reference.Addr);
    }
    /// <summary>
    /// A defined name (SalesAmounts) or a table column (SalesDetails[小計]) kept as written and linked to the
    /// top-left cell of the range it resolved to. Constants and whole rows or columns are left out.
    /// </summary>
    private static FormulaOperand? NamedLink(string formula, int offset, SymbolRange span, FormulaReference reference)
    {
        var start = offset + span.Start;
        if (reference.Sheet is null || reference.Literal is not null
            || start < 0 || span.Length <= 0 || start + span.Length > formula.Length
            || (reference.R1 == 1 && reference.R2 == 1048576) || (reference.C1 == 1 && reference.C2 == 16384))
            return null;
        var single = reference.R1 == reference.R2 && reference.C1 == reference.C2;
        return new(start, span.Length, reference.Sheet, Address(reference.R1, reference.C1), null,
            LinkOnly: true, Range: single ? null : reference.Addr);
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

    private static FormulaOperand? TryCreateOperand(string formula, int offset, SymbolRange span, FormulaReference reference,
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
            ? new(start, length, reference.Sheet, Address(reference.R1, reference.C1), null, acceptsText)
            : null;
    }

    private static FormulaNode? Parse(string formula, out int offset)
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

    private static bool CheckFunction(string name, HashSet<string> warnings)
    {
        var shortName = ShortFunctionName(name);
        if (DynamicFunctions.Contains(shortName))
            warnings.Add($"{shortName.ToUpperInvariant()}: 動的に決まる参照は未確定");
        return ConditionalFunctions.Contains(shortName);
    }

    /// <summary>
    /// The name without the file's prefixes for newer functions (_xlfn._xlws.SORT → SORT). Dots that belong
    /// to the name itself stay: CEILING.MATH.
    /// </summary>
    private static string ShortFunctionName(string name)
    {
        while (name.StartsWith("_xl", StringComparison.OrdinalIgnoreCase) && name.IndexOf('.') is > 0 and var dot)
            name = name[(dot + 1)..];
        return name;
    }

    private void AddName(string name, string scope, List<FormulaReference> references, HashSet<string> warnings)
    {
        if (!_sheets.ContainsKey(scope))
        {
            warnings.Add("シート名を解決できません: " + scope);
            return;
        }

        var candidates = _names[name];
        var definition = candidates.FirstOrDefault(n => string.Equals(n.SheetScope, scope, StringComparison.OrdinalIgnoreCase))
            ?? candidates.FirstOrDefault(n => n.SheetScope is null);
        if (definition is null)
        {
            warnings.Add("未解決の名前または参照: " + name);
            return;
        }

        if (!_parsedNames.TryGetValue(definition, out var parsed))
        {
            parsed = Parse(definition.RefersTo, out _);
            _parsedNames[definition] = parsed;
        }

        var target = parsed?.Sheet ?? definition.SheetScope;
        if (parsed is { Kind: FormulaNodeKind.Reference } && target is not null
            && IsFixed(parsed.Area.First) && IsFixed(parsed.Area.Second))
        {
            AddArea(target, parsed.Area, definition.Name, references, warnings);
            return;
        }

        var literal = definition.RefersTo.Trim().TrimStart('=').Trim();
        if (parsed is { Kind: FormulaNodeKind.Literal }
            || double.TryParse(literal, NumberStyles.Float, CultureInfo.InvariantCulture, out var num) && double.IsFinite(num))
        {
            references.Add(new(Alias: definition.Name, Literal: literal));
            return;
        }
        warnings.Add("固定のセル範囲ではない名前: " + definition.Name);
    }

    private static bool IsFixed(RowCol point) =>
        point.RowType != ReferenceAxisType.Relative && point.ColumnType != ReferenceAxisType.Relative;

    private void AddArea(string target, ReferenceArea area, string? alias, List<FormulaReference> refs, HashSet<string> warnings)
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

    private static string Address(int row, int column) =>
        new RowCol(ReferenceAxisType.Relative, row, ReferenceAxisType.Relative, column, ReferenceStyle.A1).GetDisplayStringA1();
}
