using System.Globalization;
using ClosedXML.Excel;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellTrace.Infrastructure.Excel;

/// <summary>
/// The sheet's conditional formats that can be worked out from the saved values, read from the file: ClosedXML reads
/// a rule's format without telling which parts it sets, and not its priority.
/// </summary>
/// <remarks>
/// Shown: comparisons with constants or with one cell of the same sheet, top and bottom, above and below average,
/// duplicates and unique values, texts that contain, begin or end with a text, errors, dates in a period, colour scales
/// and data bars. Not shown: rules with a formula, which would need calculating, and icon sets.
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
        var type = rule.Type?.Value;
        if (type == ConditionalFormatValues.ColorScale)
            return rule.GetFirstChild<ColorScale>() is { } scale && Scale(scale) is { } colours
                ? new(ranges, priority, stop, null, null, colours, null)
                : null;
        if (type == ConditionalFormatValues.DataBar)
            return rule.GetFirstChild<DataBar>() is { } bar && Bar(bar, rule) is { } shown
                ? new(ranges, priority, stop, null, null, null, shown)
                : null;
        var format = rule.FormatId?.Value is { } id && id < formats.Length ? formats[id] : null;
        return format is not null && Test(rule, type, ranges[0]) is { } test
            ? new(ranges, priority, stop, format, test, null, null)
            : null;
    }

    /// <summary>What a rule that applies a format checks; none for a kind that cannot be worked out.</summary>
    private static RuleTest? Test(ConditionalFormattingRule rule, ConditionalFormatValues? type, CellRange anchor)
    {
        if (type == ConditionalFormatValues.CellIs)
        {
            var operands = rule.Elements<Formula>().Select(formula => Operand(formula.Text, anchor)).ToArray();
            var comparison = rule.Operator?.Value;
            var needed = comparison == ConditionalFormattingOperatorValues.Between
                || comparison == ConditionalFormattingOperatorValues.NotBetween ? 2 : 1;
            return comparison is { } op && operands.Length >= needed && operands.All(o => o is not null)
                ? new Comparison(op, [.. operands.OfType<Operand>()])
                : null;
        }
        if (type == ConditionalFormatValues.Top10)
            return rule.Rank?.Value is { } rank and > 0
                ? new RankTest(rule.Bottom?.Value ?? false, rule.Percent?.Value ?? false, (int)rank)
                : null;
        if (type == ConditionalFormatValues.AboveAverage)
            return new AverageTest(rule.AboveAverage?.Value ?? true, rule.EqualAverage?.Value ?? false, rule.StdDev?.Value ?? 0);
        if (type == ConditionalFormatValues.DuplicateValues || type == ConditionalFormatValues.UniqueValues)
            return new DuplicateTest(type == ConditionalFormatValues.UniqueValues);
        if (type == ConditionalFormatValues.ContainsErrors || type == ConditionalFormatValues.NotContainsErrors)
            return new ErrorTest(type == ConditionalFormatValues.ContainsErrors);
        if (type == ConditionalFormatValues.TimePeriod)
            return rule.TimePeriod?.Value is { } period ? new PeriodTest(period) : null;
        var kind = type == ConditionalFormatValues.ContainsText ? TextKind.Contains
            : type == ConditionalFormatValues.NotContainsText ? TextKind.NotContains
            : type == ConditionalFormatValues.BeginsWith ? TextKind.BeginsWith
            : type == ConditionalFormatValues.EndsWith ? TextKind.EndsWith
            : (TextKind?)null;
        return kind is { } k && rule.Text?.Value is { } text ? new TextTest(k, text) : null;
    }

    private static ColourScale? Scale(ColorScale scale)
    {
        var points = scale.Elements<ConditionalFormatValueObject>().Select(Point).ToArray();
        var colors = scale.Elements<Color>().Select(color => Colour(color.Rgb, color.Theme, color.Tint, color.Indexed)).ToArray();
        return points.Length is >= 2 and <= 3 && colors.Length == points.Length && points.All(p => p is not null)
            && colors.All(c => c is not null)
            ? new ColourScale([.. points.OfType<ScalePoint>()], [.. colors.OfType<GradientStopColor>()])
            : null;
    }

    /// <summary>
    /// A data bar. Excel 2007's bars run from 10% to 90% of the cell; a bar Excel 2010 or later wrote also carries an
    /// extension, and those run from 0% to 100% unless it says otherwise.
    /// </summary>
    private static DataBarRule? Bar(DataBar bar, ConditionalFormattingRule rule)
    {
        var points = bar.Elements<ConditionalFormatValueObject>().Select(Point).ToArray();
        var colour = bar.GetFirstChild<Color>() is { } c ? Colour(c.Rgb, c.Theme, c.Tint, c.Indexed) : null;
        if (points.Length != 2 || points.Any(p => p is null) || colour is null)
            return null;
        var modern = rule.GetFirstChild<ConditionalFormattingRuleExtensionList>() is not null;
        var shortest = bar.MinLength?.Value ?? (modern ? 0u : 10u);
        var longest = bar.MaxLength?.Value ?? (modern ? 100u : 90u);
        return new(points[0]!, points[1]!, colour, (int)Math.Min(shortest, 100), (int)Math.Clamp(longest, shortest, 100));
    }

    /// <summary>A differential format: what a conditional format or a part of a custom table style sets.</summary>
    internal static ConditionalFormat Format(DifferentialFormat format)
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

    /// <summary>A comparison's operand: a constant, or one cell of the same sheet; none for anything else.</summary>
    private static Operand? Operand(string formula, CellRange anchor) =>
        Constant(formula) is { } constant ? new Operand(constant, null)
        : CellOperand.Parse(formula.Trim().TrimStart('='), anchor) is { } cell ? new Operand(null, cell)
        : null;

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

    internal static (int Row, int Column)? Address(string address)
    {
        var column = 0;
        var index = 0;
        address = address.Replace("$", "");
        for (; index < address.Length && char.IsAsciiLetter(address[index]); index++)
            column = column * 26 + char.ToUpperInvariant(address[index]) - 'A' + 1;
        return index is > 0 and <= 3 && int.TryParse(address[index..], NumberStyles.None, CultureInfo.InvariantCulture, out var row)
            && row > 0
            ? (row, column) : null;
    }
}

/// <summary>
/// A rule the viewer shows: a test that applies a format, a colour scale or a data bar. The test of a rule written
/// for its first range's top-left cell moves with the cell, as Excel's relative references do.
/// </summary>
internal sealed record ConditionalRule(
    CellRange[] Ranges, int Priority, bool StopIfTrue, ConditionalFormat? Format, RuleTest? Test,
    ColourScale? Scale, DataBarRule? Bar)
{
    public bool Covers(int row, int column) =>
        Ranges.Any(range => row >= range.FirstRow && row <= range.LastRow
            && column >= range.FirstColumn && column <= range.LastColumn);
}

internal sealed record CellRange(int FirstRow, int FirstColumn, int LastRow, int LastColumn);

/// <summary>What a rule's format sets; an absent part leaves the cell's own.</summary>
internal sealed record ConditionalFormat(
    GradientStopColor? Fill, GradientStopColor? FontColor, bool? Bold, bool? Italic, bool? Underline, bool? Strikethrough);

/// <summary>What a rule checks of a cell's value.</summary>
internal abstract record RuleTest;

/// <summary>Compares the value with constants or cells, as Excel's "cell value" rules do.</summary>
internal sealed record Comparison(ConditionalFormattingOperatorValues Operator, Operand[] Operands) : RuleTest;

/// <summary>A constant, or a cell of the same sheet.</summary>
internal sealed record Operand(XLCellValue? Constant, CellOperand? Cell);

/// <summary>
/// A cell a rule refers to, such as $J$1 or J1: a relative row or column moves with the cell the rule is checking,
/// counted from the top-left cell of the rule's first range.
/// </summary>
internal sealed record CellOperand(int Row, int Column, bool RowFixed, bool ColumnFixed, CellRange Anchor)
{
    public static CellOperand? Parse(string text, CellRange anchor)
    {
        var columnFixed = text.StartsWith('$');
        var digits = text.IndexOfAny("0123456789".ToCharArray());
        if (digits <= 0 || ExcelConditionalFormats.Address(text) is not { } at)
            return null;
        return new(at.Row, at.Column, text[digits - 1] == '$', columnFixed, anchor);
    }

    public (int Row, int Column) For(int row, int column) =>
        (RowFixed ? Row : Row + row - Anchor.FirstRow, ColumnFixed ? Column : Column + column - Anchor.FirstColumn);
}

/// <summary>Among the highest or lowest values of the rule's cells, by count or by percent.</summary>
internal sealed record RankTest(bool Bottom, bool Percent, int Rank) : RuleTest;

/// <summary>Above or below the average of the rule's cells, optionally by standard deviations.</summary>
internal sealed record AverageTest(bool Above, bool Equal, int StdDev) : RuleTest;

/// <summary>A value that appears more than once among the rule's cells, or only once.</summary>
internal sealed record DuplicateTest(bool Unique) : RuleTest;

/// <summary>An error value, or anything but one.</summary>
internal sealed record ErrorTest(bool Errors) : RuleTest;

internal enum TextKind { Contains, NotContains, BeginsWith, EndsWith }

/// <summary>The value's text contains, begins or ends with a text, ignoring case.</summary>
internal sealed record TextTest(TextKind Kind, string Text) : RuleTest;

/// <summary>A date in a period around today, such as this week or the last 7 days.</summary>
internal sealed record PeriodTest(TimePeriodValues Period) : RuleTest;

internal enum ScaleKind { Min, Max, Number, Percent, Percentile }

internal sealed record ScalePoint(ScaleKind Kind, double Value);

internal sealed record ColourScale(ScalePoint[] Points, GradientStopColor[] Colors);

/// <summary>A data bar: the values at its shortest and longest, its colour, and its lengths in percent of the cell.</summary>
internal sealed record DataBarRule(ScalePoint Low, ScalePoint High, GradientStopColor Color, int Shortest, int Longest);

/// <summary>What the sheet's conditional formats give one cell, with colours resolved.</summary>
internal sealed record ConditionalLook(
    (int R, int G, int B)? Fill, (int R, int G, int B)? FontColor, bool? Bold, bool? Italic, bool? Underline,
    bool? Strikethrough, (int Length, (int R, int G, int B) Color)? Bar = null);
