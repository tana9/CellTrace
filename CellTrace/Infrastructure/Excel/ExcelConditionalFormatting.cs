using ClosedXML.Excel;

namespace CellTrace.Infrastructure.Excel;

/// <summary>
/// Works out which of the sheet's conditional formats apply to a cell, as Excel does: in priority order, each
/// matching rule sets what the rules before it left, and a matching rule that stops the rest ends the search.
/// Values are the saved ones; nothing is calculated.
/// </summary>
internal sealed class ExcelConditionalFormatting
{
    /// <summary>Rows per block of the index that narrows the rules to those whose ranges reach a cell's rows.</summary>
    private const int BlockRows = 64;

    private readonly Dictionary<int, ConditionalRule[]> _byBlock;
    private readonly ConditionalRangeValues _values;
    private readonly ConditionalTests _tests;

    /// <param name="today">The day that date periods such as "this week" count from; today by default.</param>
    public ExcelConditionalFormatting(IXLWorksheet sheet, ConditionalRule[] rules, DateTime? today = null)
    {
        _values = new ConditionalRangeValues(sheet);
        _tests = new ConditionalTests(sheet, _values, today ?? DateTime.Today);
        _byBlock = Index(rules, sheet.LastRowUsed(XLCellsUsedOptions.Contents)?.RowNumber() ?? 0);
    }

    /// <summary>The rules by block of rows, in priority order, up to the last row with a value.</summary>
    private static Dictionary<int, ConditionalRule[]> Index(ConditionalRule[] rules, int lastRow)
    {
        var blocks = new Dictionary<int, List<ConditionalRule>>();
        foreach (var rule in rules)
            foreach (var block in rule.Ranges
                .Where(range => range.FirstRow <= lastRow)
                .SelectMany(range => Enumerable.Range(
                    (range.FirstRow - 1) / BlockRows, (Math.Min(range.LastRow, lastRow) - 1) / BlockRows - (range.FirstRow - 1) / BlockRows + 1))
                .Distinct())
            {
                if (!blocks.TryGetValue(block, out var list))
                    blocks[block] = list = [];
                list.Add(rule);
            }
        return blocks.ToDictionary(entry => entry.Key, entry => entry.Value.ToArray());
    }

    public ConditionalLook? For(IXLCell cell, XLCellValue value, Func<GradientStopColor, (int R, int G, int B)?> resolve)
    {
        var (row, column) = (cell.Address.RowNumber, cell.Address.ColumnNumber);
        if (value.IsBlank || !_byBlock.TryGetValue((row - 1) / BlockRows, out var rules))
            return null;
        (int R, int G, int B)? fill = null, font = null;
        (int, (int R, int G, int B))? bar = null;
        bool? bold = null, italic = null, underline = null, strike = null;
        var matched = false;
        foreach (var rule in rules)
        {
            if (!rule.Covers(row, column))
                continue;
            if (rule.Scale is { } scale)
            {
                if (value.IsUnifiedNumber && ConditionalScales.Colour(scale, value.GetUnifiedNumber(), _values.Numbers(rule), resolve) is { } colour)
                {
                    fill ??= colour;
                    matched = true;
                }
                continue;
            }
            if (rule.Bar is { } dataBar)
            {
                if (value.IsUnifiedNumber && bar is null && ConditionalScales.Bar(dataBar, value.GetUnifiedNumber(), _values.Numbers(rule), resolve) is { } shown)
                {
                    bar = shown;
                    matched = true;
                }
                continue;
            }
            if (rule.Test is not { } test || rule.Format is not { } format || !_tests.Matches(rule, test, value, row, column))
                continue;
            matched = true;
            fill ??= format.Fill is { } f ? resolve(f) : null;
            font ??= format.FontColor is { } c ? resolve(c) : null;
            bold ??= format.Bold;
            italic ??= format.Italic;
            underline ??= format.Underline;
            strike ??= format.Strikethrough;
            if (rule.StopIfTrue)
                break;
        }
        return matched ? new(fill, font, bold, italic, underline, strike, bar) : null;
    }
}
