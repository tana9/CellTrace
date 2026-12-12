using System.Globalization;
using ClosedXML.Excel;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellTrace.Infrastructure.Excel;

/// <summary>
/// The sheet's conditional formats that compare a cell with constants, and its colour scales, read from the file:
/// ClosedXML reads a rule's format without telling which parts it sets, and not its priority.
/// </summary>
/// <remarks>
/// A rule that compares with a formula, a cell or anything but a number or a text, and the other kinds of rules
/// (formulas, top and bottom, duplicates, text, dates, data bars and icon sets), are not shown.
/// </remarks>
internal static class ExcelConditionalFormats
{
    /// <summary>The sheet's rules that the viewer can show, in priority order.</summary>
    public static ConditionalRule[] Read(Worksheet worksheet, WorkbookPart workbook)
    {
        var formats = workbook.WorkbookStylesPart?.Stylesheet?.DifferentialFormats?.Elements<DifferentialFormat>()
            .Select(Format).ToArray() ?? [];
        return [.. worksheet.Elements<ConditionalFormatting>()
            .SelectMany(formatting =>
            {
                var ranges = Ranges(formatting.SequenceOfReferences?.InnerText);
                return formatting.Elements<ConditionalFormattingRule>().Select(rule => Rule(rule, ranges, formats));
            })
            .OfType<ConditionalRule>()
            .OrderBy(rule => rule.Priority)];
    }

    private static ConditionalRule? Rule(ConditionalFormattingRule rule, CellRange[] ranges, ConditionalFormat[] formats)
    {
        if (ranges.Length == 0)
            return null;
        var priority = rule.Priority?.Value ?? int.MaxValue;
        var stop = rule.StopIfTrue?.Value ?? false;
        if (rule.Type?.Value == ConditionalFormatValues.CellIs)
        {
            var constants = rule.Elements<Formula>().Select(formula => Constant(formula.Text)).ToArray();
            var format = rule.FormatId?.Value is { } id && id < formats.Length ? formats[id] : null;
            if (format is null || rule.Operator?.Value is not { } comparison || constants.Any(c => c is null)
                || constants.Length < (comparison == ConditionalFormattingOperatorValues.Between
                    || comparison == ConditionalFormattingOperatorValues.NotBetween ? 2 : 1))
                return null;
            return new(ranges, priority, stop, format, new Comparison(comparison, [.. constants.OfType<XLCellValue>()]), null);
        }
        if (rule.Type?.Value == ConditionalFormatValues.ColorScale && rule.GetFirstChild<ColorScale>() is { } scale)
        {
            var points = scale.Elements<ConditionalFormatValueObject>().Select(Point).ToArray();
            var colors = scale.Elements<Color>().Select(color => Colour(color.Rgb, color.Theme, color.Tint, color.Indexed)).ToArray();
            if (points.Length is < 2 or > 3 || colors.Length != points.Length || points.Any(p => p is null) || colors.Any(c => c is null))
                return null;
            return new(ranges, priority, stop, null, null, new ColourScale([.. points.OfType<ScalePoint>()], [.. colors.OfType<GradientStopColor>()]));
        }
        return null;
    }

    private static ConditionalFormat Format(DifferentialFormat format)
    {
        var font = format.Font;
        var fill = format.Fill?.PatternFill;
        // A conditional format's solid fill keeps its colour as the background colour; the pattern colour is a fallback.
        var fillColour = fill is null || fill.PatternType?.Value == PatternValues.None ? null
            : (fill.BackgroundColor is { } back ? Colour(back.Rgb, back.Theme, back.Tint, back.Indexed) : null)
                ?? (fill.ForegroundColor is { } fore ? Colour(fore.Rgb, fore.Theme, fore.Tint, fore.Indexed) : null);
        var fontColour = font?.Color is { } color ? Colour(color.Rgb, color.Theme, color.Tint, color.Indexed) : null;
        return new(fillColour, fontColour,
            font?.Bold is { } bold ? bold.Val?.Value ?? true : null,
            font?.Italic is { } italic ? italic.Val?.Value ?? true : null,
            font?.Underline is { } underline ? underline.Val?.Value != UnderlineValues.None : null,
            font?.Strike is { } strike ? strike.Val?.Value ?? true : null);
    }

    private static GradientStopColor? Colour(
        DocumentFormat.OpenXml.HexBinaryValue? rgb, DocumentFormat.OpenXml.UInt32Value? theme,
        DocumentFormat.OpenXml.DoubleValue? tint, DocumentFormat.OpenXml.UInt32Value? indexed) =>
        theme?.Value is { } themeIndex ? new(null, themeIndex, tint?.Value ?? 0, null)
        : rgb?.Value is { } argb ? new(argb, null, tint?.Value ?? 0, null)
        : indexed?.Value is { } index ? new(null, null, 0, index)
        : null;

    private static ScalePoint? Point(ConditionalFormatValueObject point)
    {
        var value = double.TryParse(point.Val?.Value, NumberStyles.Float, CultureInfo.InvariantCulture, out var number)
            ? number : (double?)null;
        var kind = point.Type?.Value;
        if (kind == ConditionalFormatValueObjectValues.Min) return new(ScaleKind.Min, 0);
        if (kind == ConditionalFormatValueObjectValues.Max) return new(ScaleKind.Max, 0);
        if (value is not { } v) return null;
        if (kind == ConditionalFormatValueObjectValues.Number) return new(ScaleKind.Number, v);
        if (kind == ConditionalFormatValueObjectValues.Percent) return new(ScaleKind.Percent, v);
        if (kind == ConditionalFormatValueObjectValues.Percentile) return new(ScaleKind.Percentile, v);
        return null;
    }

    /// <summary>A rule's constant: a number, a text in double quotes, TRUE or FALSE; none for anything else.</summary>
    internal static XLCellValue? Constant(string formula)
    {
        var text = formula.Trim();
        if (double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out var number))
            return number;
        if (text.Length >= 2 && text[0] == '"' && text[^1] == '"' && !text[1..^1].Replace("\"\"", "").Contains('"'))
            return text[1..^1].Replace("\"\"", "\"");
        if (text.Equals("TRUE", StringComparison.OrdinalIgnoreCase))
            return true;
        if (text.Equals("FALSE", StringComparison.OrdinalIgnoreCase))
            return false;
        return null;
    }

    private static CellRange[] Ranges(string? sequence) =>
        [.. (sequence ?? "").Split(' ', StringSplitOptions.RemoveEmptyEntries).Select(Range).OfType<CellRange>()];

    private static CellRange? Range(string reference)
    {
        var parts = reference.Split(':');
        if (parts.Length > 2 || Address(parts[0]) is not { } first)
            return null;
        if (parts.Length == 1)
            return new(first.Row, first.Column, first.Row, first.Column);
        return Address(parts[1]) is { } last
            ? new(Math.Min(first.Row, last.Row), Math.Min(first.Column, last.Column),
                Math.Max(first.Row, last.Row), Math.Max(first.Column, last.Column))
            : null;
    }

    private static (int Row, int Column)? Address(string address)
    {
        var column = 0;
        var index = 0;
        address = address.Replace("$", "");
        for (; index < address.Length && char.IsAsciiLetter(address[index]); index++)
            column = column * 26 + char.ToUpperInvariant(address[index]) - 'A' + 1;
        return index > 0 && int.TryParse(address[index..], NumberStyles.None, CultureInfo.InvariantCulture, out var row)
            ? (row, column) : null;
    }
}

/// <summary>A conditional rule the viewer shows: a comparison that applies a format, or a colour scale.</summary>
internal sealed record ConditionalRule(
    CellRange[] Ranges, int Priority, bool StopIfTrue, ConditionalFormat? Format, Comparison? Comparison,
    ColourScale? Scale)
{
    public bool Covers(int row, int column) =>
        Ranges.Any(range => row >= range.FirstRow && row <= range.LastRow
            && column >= range.FirstColumn && column <= range.LastColumn);
}

internal sealed record CellRange(int FirstRow, int FirstColumn, int LastRow, int LastColumn);

/// <summary>What a rule's format sets; an absent part leaves the cell's own.</summary>
internal sealed record ConditionalFormat(
    GradientStopColor? Fill, GradientStopColor? FontColor, bool? Bold, bool? Italic, bool? Underline, bool? Strikethrough);

internal sealed record Comparison(ConditionalFormattingOperatorValues Operator, XLCellValue[] Constants);

internal enum ScaleKind { Min, Max, Number, Percent, Percentile }

internal sealed record ScalePoint(ScaleKind Kind, double Value);

internal sealed record ColourScale(ScalePoint[] Points, GradientStopColor[] Colors);

/// <summary>What the sheet's conditional formats give one cell, with colours resolved.</summary>
internal sealed record ConditionalLook(
    (int R, int G, int B)? Fill, (int R, int G, int B)? FontColor, bool? Bold, bool? Italic, bool? Underline,
    bool? Strikethrough);

/// <summary>
/// Works out which of the sheet's conditional formats apply to a cell, as Excel does: in priority order, each
/// matching rule sets what the rules before it left, and a matching rule that stops the rest ends the search.
/// </summary>
internal sealed class ExcelConditionalFormatting(IXLWorksheet sheet, ConditionalRule[] rules)
{
    private readonly Dictionary<ConditionalRule, double[]> _numbers = [];

    public bool IsEmpty => rules.Length == 0;

    public ConditionalLook? For(IXLCell cell, XLCellValue value, Func<GradientStopColor, (int R, int G, int B)?> resolve)
    {
        if (rules.Length == 0 || value.IsBlank || value.IsError)
            return null;
        var (row, column) = (cell.Address.RowNumber, cell.Address.ColumnNumber);
        (int R, int G, int B)? fill = null, font = null;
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
            if (rule.Comparison is not { } comparison || rule.Format is not { } format || !Matches(comparison, value))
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
        return matched ? new(fill, font, bold, italic, underline, strike) : null;
    }

    private static bool Matches(Comparison comparison, XLCellValue value)
    {
        var first = Compare(value, comparison.Constants[0]);
        if (comparison.Operator == ConditionalFormattingOperatorValues.Between
            || comparison.Operator == ConditionalFormattingOperatorValues.NotBetween)
        {
            // Excel takes the two bounds in either order.
            var second = Compare(value, comparison.Constants[1]);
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

    private (int R, int G, int B)? Scale(ConditionalRule rule, ColourScale scale, double value,
        Func<GradientStopColor, (int R, int G, int B)?> resolve)
    {
        var numbers = Numbers(rule);
        if (numbers.Length == 0)
            return null;
        var points = scale.Points.Select(point => point.Kind switch
        {
            ScaleKind.Min => numbers[0],
            ScaleKind.Max => numbers[^1],
            ScaleKind.Number => point.Value,
            ScaleKind.Percent => numbers[0] + (numbers[^1] - numbers[0]) * point.Value / 100,
            _ => Percentile(numbers, point.Value / 100),
        }).ToArray();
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

    /// <summary>The rule's numbers in order, which its scale's lowest, highest and percentile points come from.</summary>
    private double[] Numbers(ConditionalRule rule)
    {
        if (!_numbers.TryGetValue(rule, out var numbers))
        {
            numbers = [.. rule.Ranges
                .SelectMany(range => sheet.Range(range.FirstRow, range.FirstColumn, range.LastRow, range.LastColumn)
                    .CellsUsed(XLCellsUsedOptions.Contents))
                .Select(cell => cell.HasFormula ? cell.CachedValue : cell.Value)
                .Where(value => value.IsUnifiedNumber)
                .Select(value => value.GetUnifiedNumber())
                .Order()];
            _numbers[rule] = numbers;
        }
        return numbers;
    }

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
