using System.Globalization;
using ClosedXML.Excel;
using DocumentFormat.OpenXml.Spreadsheet;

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

    private readonly IXLWorksheet _sheet;
    private readonly ConditionalRule[] _rules;
    private readonly Dictionary<int, ConditionalRule[]> _byBlock;
    private readonly Dictionary<ConditionalRule, XLCellValue[]> _values = [];
    private readonly Dictionary<ConditionalRule, double[]> _numbers = [];
    private readonly Dictionary<ConditionalRule, Dictionary<string, int>> _counts = [];
    private readonly DateTime _today;

    /// <param name="today">The day that date periods such as "this week" count from; today by default.</param>
    public ExcelConditionalFormatting(IXLWorksheet sheet, ConditionalRule[] rules, DateTime? today = null)
    {
        _sheet = sheet;
        _rules = rules;
        _today = (today ?? DateTime.Today).Date;
        _byBlock = Index(rules, sheet.LastRowUsed(XLCellsUsedOptions.Contents)?.RowNumber() ?? 0);
    }

    public bool IsEmpty => _rules.Length == 0;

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
                if (value.IsUnifiedNumber && Scale(rule, scale, value.GetUnifiedNumber(), resolve) is { } colour)
                {
                    fill ??= colour;
                    matched = true;
                }
                continue;
            }
            if (rule.Bar is { } dataBar)
            {
                if (value.IsUnifiedNumber && bar is null && Bar(rule, dataBar, value.GetUnifiedNumber(), resolve) is { } shown)
                {
                    bar = shown;
                    matched = true;
                }
                continue;
            }
            if (rule.Test is not { } test || rule.Format is not { } format || !Matches(rule, test, value, row, column))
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

    private bool Matches(ConditionalRule rule, RuleTest test, XLCellValue value, int row, int column)
    {
        if (test is ErrorTest errors)
            return value.IsError == errors.Errors;
        if (value.IsError)
            return false;
        return test switch
        {
            Comparison comparison => Matches(comparison, value, row, column),
            RankTest rank => Ranks(rule, rank, value),
            AverageTest average => Averages(rule, average, value),
            DuplicateTest duplicate => Counts(rule).GetValueOrDefault(Key(value)) is var count
                && (duplicate.Unique ? count == 1 : count > 1),
            TextTest text => Texts(text, value),
            PeriodTest period => value.IsUnifiedNumber && InPeriod(period.Period, value.GetUnifiedNumber()),
            _ => false,
        };
    }

    private bool Matches(Comparison comparison, XLCellValue value, int row, int column)
    {
        var operands = new XLCellValue[comparison.Operands.Length];
        for (var i = 0; i < operands.Length; i++)
        {
            if (Operand(comparison.Operands[i], row, column) is not { } operand)
                return false;
            operands[i] = operand;
        }
        var first = Compare(value, operands[0]);
        if (comparison.Operator == ConditionalFormattingOperatorValues.Between
            || comparison.Operator == ConditionalFormattingOperatorValues.NotBetween)
        {
            // Excel takes the two bounds in either order.
            var second = Compare(value, operands[1]);
            var inside = (first >= 0 && second <= 0) || (first <= 0 && second >= 0);
            return comparison.Operator == ConditionalFormattingOperatorValues.Between ? inside : !inside;
        }
        var op = comparison.Operator;
        return op == ConditionalFormattingOperatorValues.Equal ? first == 0
            : op == ConditionalFormattingOperatorValues.NotEqual ? first != 0
            : op == ConditionalFormattingOperatorValues.GreaterThan ? first > 0
            : op == ConditionalFormattingOperatorValues.GreaterThanOrEqual ? first >= 0
            : op == ConditionalFormattingOperatorValues.LessThan ? first < 0
            : op == ConditionalFormattingOperatorValues.LessThanOrEqual && first <= 0;
    }

    /// <summary>A constant, or the saved value of the cell an operand points at; an empty cell counts as 0.</summary>
    private XLCellValue? Operand(Operand operand, int row, int column)
    {
        if (operand.Constant is { } constant)
            return constant;
        var (r, c) = operand.Cell!.For(row, column);
        if (r is < 1 or > XLHelper.MaxRowNumber || c is < 1 or > XLHelper.MaxColumnNumber)
            return null;
        var cell = _sheet.Cell(r, c);
        var value = cell.HasFormula ? cell.CachedValue : cell.Value;
        if (value.IsError)
            return null;
        return value.IsBlank ? 0 : value;
    }

    /// <summary>Excel's order of values: numbers, then texts ignoring case, then FALSE and TRUE.</summary>
    private static int Compare(XLCellValue value, XLCellValue constant)
    {
        var (rank, other) = (Rank(value), Rank(constant));
        if (rank != other)
            return rank.CompareTo(other);
        return rank switch
        {
            0 => value.GetUnifiedNumber().CompareTo(constant.GetUnifiedNumber()),
            1 => string.Compare(value.GetText(), constant.GetText(), CultureInfo.InvariantCulture, CompareOptions.IgnoreCase),
            _ => value.GetBoolean().CompareTo(constant.GetBoolean()),
        };
    }

    private static int Rank(XLCellValue value) => value.IsUnifiedNumber ? 0 : value.IsText ? 1 : 2;

    /// <summary>Among the top or bottom values, ties included: a percent counts at least one value.</summary>
    private bool Ranks(ConditionalRule rule, RankTest test, XLCellValue value)
    {
        var numbers = Numbers(rule);
        if (!value.IsUnifiedNumber || numbers.Length == 0)
            return false;
        var count = test.Percent ? Math.Max(1, (int)(numbers.Length * (long)test.Rank / 100)) : Math.Min(test.Rank, numbers.Length);
        var number = value.GetUnifiedNumber();
        return test.Bottom ? number <= numbers[count - 1] : number >= numbers[^count];
    }

    /// <summary>Above or below the average of the numbers, or beyond it by standard deviations of the population.</summary>
    private bool Averages(ConditionalRule rule, AverageTest test, XLCellValue value)
    {
        var numbers = Numbers(rule);
        if (!value.IsUnifiedNumber || numbers.Length == 0)
            return false;
        var mean = numbers.Average();
        var spread = test.StdDev == 0 ? 0 : test.StdDev * Math.Sqrt(numbers.Sum(n => (n - mean) * (n - mean)) / numbers.Length);
        var number = value.GetUnifiedNumber();
        return test.Above
            ? (test.Equal ? number >= mean + spread : number > mean + spread)
            : (test.Equal ? number <= mean - spread : number < mean - spread);
    }

    private static bool Texts(TextTest test, XLCellValue value)
    {
        var text = value.IsText ? value.GetText()
            : value.IsBoolean ? (value.GetBoolean() ? "TRUE" : "FALSE")
            : value.GetUnifiedNumber().ToString(CultureInfo.InvariantCulture);
        var comparison = StringComparison.OrdinalIgnoreCase;
        return test.Kind switch
        {
            TextKind.Contains => text.Contains(test.Text, comparison),
            TextKind.NotContains => !text.Contains(test.Text, comparison),
            TextKind.BeginsWith => text.StartsWith(test.Text, comparison),
            _ => text.EndsWith(test.Text, comparison),
        };
    }

    /// <summary>Whether a date falls in a period around today; Excel's weeks start on Sunday.</summary>
    private bool InPeriod(TimePeriodValues period, double serial)
    {
        if (serial is < -657435 or > 2958465)
            return false;
        var date = DateTime.FromOADate(serial).Date;
        var week = _today.AddDays(-(int)_today.DayOfWeek);
        var month = new DateTime(_today.Year, _today.Month, 1);
        bool Between(DateTime first, DateTime last) => date >= first && date <= last;
        return period == TimePeriodValues.Today ? date == _today
            : period == TimePeriodValues.Yesterday ? date == _today.AddDays(-1)
            : period == TimePeriodValues.Tomorrow ? date == _today.AddDays(1)
            : period == TimePeriodValues.Last7Days ? Between(_today.AddDays(-6), _today)
            : period == TimePeriodValues.ThisWeek ? Between(week, week.AddDays(6))
            : period == TimePeriodValues.LastWeek ? Between(week.AddDays(-7), week.AddDays(-1))
            : period == TimePeriodValues.NextWeek ? Between(week.AddDays(7), week.AddDays(13))
            : period == TimePeriodValues.ThisMonth ? Between(month, month.AddMonths(1).AddDays(-1))
            : period == TimePeriodValues.LastMonth ? Between(month.AddMonths(-1), month.AddDays(-1))
            : period == TimePeriodValues.NextMonth && Between(month.AddMonths(1), month.AddMonths(2).AddDays(-1));
    }

    private (int R, int G, int B)? Scale(ConditionalRule rule, ColourScale scale, double value,
        Func<GradientStopColor, (int R, int G, int B)?> resolve)
    {
        var numbers = Numbers(rule);
        if (numbers.Length == 0)
            return null;
        var points = scale.Points.Select(point => Position(point, numbers)).ToArray();
        var colours = scale.Colors.Select(resolve).ToArray();
        if (colours.Any(c => c is null))
            return null;
        if (value <= points[0])
            return colours[0];
        for (var i = 1; i < points.Length; i++)
        {
            if (value > points[i])
                continue;
            var span = points[i] - points[i - 1];
            var share = span <= 0 ? 1 : (value - points[i - 1]) / span;
            var (low, high) = (colours[i - 1]!.Value, colours[i]!.Value);
            return ((int)Math.Round(low.R + (high.R - low.R) * share),
                (int)Math.Round(low.G + (high.G - low.G) * share),
                (int)Math.Round(low.B + (high.B - low.B) * share));
        }
        return colours[^1];
    }

    /// <summary>The bar's length in percent of the cell and its colour.</summary>
    private (int, (int R, int G, int B))? Bar(ConditionalRule rule, DataBarRule bar, double value,
        Func<GradientStopColor, (int R, int G, int B)?> resolve)
    {
        var numbers = Numbers(rule);
        if (numbers.Length == 0 || resolve(bar.Color) is not { } colour)
            return null;
        var (low, high) = (Position(bar.Low, numbers), Position(bar.High, numbers));
        var share = high <= low ? 1 : Math.Clamp((value - low) / (high - low), 0, 1);
        return ((int)Math.Round(bar.Shortest + (bar.Longest - bar.Shortest) * share), colour);
    }

    private static double Position(ScalePoint point, double[] numbers) => point.Kind switch
    {
        ScaleKind.Min => numbers[0],
        ScaleKind.Max => numbers[^1],
        ScaleKind.Number => point.Value,
        ScaleKind.Percent => numbers[0] + (numbers[^1] - numbers[0]) * point.Value / 100,
        _ => Percentile(numbers, point.Value / 100),
    };

    /// <summary>The saved values of the rule's cells that are not empty.</summary>
    private XLCellValue[] Values(ConditionalRule rule)
    {
        if (!_values.TryGetValue(rule, out var values))
        {
            values = [.. rule.Ranges
                .SelectMany(range => _sheet.Range(range.FirstRow, range.FirstColumn, range.LastRow, range.LastColumn)
                    .CellsUsed(XLCellsUsedOptions.Contents))
                .Select(cell => cell.HasFormula ? cell.CachedValue : cell.Value)
                .Where(value => !value.IsBlank)];
            _values[rule] = values;
        }
        return values;
    }

    /// <summary>The rule's numbers in order, which its ranks, averages, scales and bars come from.</summary>
    private double[] Numbers(ConditionalRule rule)
    {
        if (!_numbers.TryGetValue(rule, out var numbers))
        {
            numbers = [.. Values(rule).Where(value => value.IsUnifiedNumber).Select(value => value.GetUnifiedNumber()).Order()];
            _numbers[rule] = numbers;
        }
        return numbers;
    }

    /// <summary>How often each value appears among the rule's cells, texts ignoring case.</summary>
    private Dictionary<string, int> Counts(ConditionalRule rule)
    {
        if (!_counts.TryGetValue(rule, out var counts))
        {
            counts = Values(rule).Where(value => !value.IsError).CountBy(Key).ToDictionary();
            _counts[rule] = counts;
        }
        return counts;
    }

    private static string Key(XLCellValue value) =>
        value.IsUnifiedNumber ? "n" + value.GetUnifiedNumber().ToString("R", CultureInfo.InvariantCulture)
        : value.IsText ? "t" + value.GetText().ToUpperInvariant()
        : value.IsBoolean ? "b" + value.GetBoolean()
        : "e";

    /// <summary>Excel's PERCENTILE.INC.</summary>
    private static double Percentile(double[] sorted, double share)
    {
        var position = (sorted.Length - 1) * Math.Clamp(share, 0, 1);
        var below = (int)Math.Floor(position);
        return below + 1 < sorted.Length
            ? sorted[below] + (sorted[below + 1] - sorted[below]) * (position - below)
            : sorted[below];
    }
}
