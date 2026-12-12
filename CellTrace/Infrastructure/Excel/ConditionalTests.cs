using System.Globalization;
using ClosedXML.Excel;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellTrace.Infrastructure.Excel;

/// <summary>Whether a cell's saved value passes a conditional format's test, such as a comparison or a top 10.</summary>
/// <param name="today">The day that date periods such as "this week" count from.</param>
internal sealed class ConditionalTests(IXLWorksheet sheet, ConditionalRangeValues values, DateTime today)
{
    private readonly IXLWorksheet _sheet = sheet;
    private readonly ConditionalRangeValues _values = values;
    private readonly DateTime _today = today.Date;

    public bool Matches(ConditionalRule rule, RuleTest test, XLCellValue value, int row, int column)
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
            DuplicateTest duplicate => _values.Count(rule, value) is var count && (duplicate.Unique ? count == 1 : count > 1),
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
        var value = cell.SavedValue();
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
        var numbers = _values.Numbers(rule);
        if (!value.IsUnifiedNumber || numbers.Length == 0)
            return false;
        var count = test.Percent ? Math.Max(1, (int)(numbers.Length * (long)test.Rank / 100)) : Math.Min(test.Rank, numbers.Length);
        var number = value.GetUnifiedNumber();
        return test.Bottom ? number <= numbers[count - 1] : number >= numbers[^count];
    }

    /// <summary>Above or below the average of the numbers, or beyond it by standard deviations of the population.</summary>
    private bool Averages(ConditionalRule rule, AverageTest test, XLCellValue value)
    {
        var numbers = _values.Numbers(rule);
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
}
