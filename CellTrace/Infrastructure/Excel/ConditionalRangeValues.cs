using System.Globalization;
using ClosedXML.Excel;

namespace CellTrace.Infrastructure.Excel;

/// <summary>
/// The saved values of the cells a conditional format covers, which its ranks, averages, duplicates, scales and
/// bars are measured against. Each rule's values are read once.
/// </summary>
internal sealed class ConditionalRangeValues(IXLWorksheet sheet)
{
    private readonly Dictionary<ConditionalRule, XLCellValue[]> _values = [];
    private readonly Dictionary<ConditionalRule, double[]> _numbers = [];
    private readonly Dictionary<ConditionalRule, Dictionary<string, int>> _counts = [];

    /// <summary>The rule's numbers in order.</summary>
    public double[] Numbers(ConditionalRule rule)
    {
        if (!_numbers.TryGetValue(rule, out var numbers))
        {
            numbers = [.. Values(rule).Where(value => value.IsUnifiedNumber).Select(value => value.GetUnifiedNumber()).Order()];
            _numbers[rule] = numbers;
        }
        return numbers;
    }

    /// <summary>How often the value appears among the rule's cells, texts ignoring case.</summary>
    public int Count(ConditionalRule rule, XLCellValue value)
    {
        if (!_counts.TryGetValue(rule, out var counts))
        {
            counts = Values(rule).Where(saved => !saved.IsError).CountBy(Key).ToDictionary();
            _counts[rule] = counts;
        }
        return counts.GetValueOrDefault(Key(value));
    }

    /// <summary>The saved values of the rule's cells that are not empty.</summary>
    private XLCellValue[] Values(ConditionalRule rule)
    {
        if (!_values.TryGetValue(rule, out var values))
        {
            values = [.. rule.Ranges
                .SelectMany(range => sheet.Range(range.FirstRow, range.FirstColumn, range.LastRow, range.LastColumn)
                    .CellsUsed(XLCellsUsedOptions.Contents))
                .Select(SavedCellValue.SavedValue)
                .Where(value => !value.IsBlank)];
            _values[rule] = values;
        }
        return values;
    }

    private static string Key(XLCellValue value) =>
        value.IsUnifiedNumber ? "n" + value.GetUnifiedNumber().ToString("R", CultureInfo.InvariantCulture)
        : value.IsText ? "t" + value.GetText().ToUpperInvariant()
        : value.IsBoolean ? "b" + value.GetBoolean()
        : "e";
}
