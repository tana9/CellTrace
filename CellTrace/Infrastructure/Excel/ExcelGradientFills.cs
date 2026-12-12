using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellTrace.Infrastructure.Excel;

/// <summary>
/// Finds the cells filled with a gradient, which ClosedXML does not read, and the colours of each gradient's stops.
/// </summary>
internal static class ExcelGradientFills
{
    /// <summary>The gradient stops of each cell format that fills with a gradient, by the format's index.</summary>
    public static IReadOnlyDictionary<uint, GradientStopColor[]> StyleStops(WorkbookPart workbook)
    {
        var stylesheet = workbook.WorkbookStylesPart?.Stylesheet;
        var fills = stylesheet?.Fills?.Elements<Fill>().ToArray() ?? [];
        var stops = new Dictionary<uint, GradientStopColor[]>();
        var index = 0u;
        foreach (var format in stylesheet?.CellFormats?.Elements<CellFormat>() ?? [])
        {
            var fillId = (int)(format.FillId?.Value ?? 0);
            if (fillId < fills.Length && fills[fillId].GradientFill is { } gradient)
            {
                var colors = gradient.Elements<GradientStop>()
                    .Select(stop => stop.Color is { } color ? StopColor(color) : null)
                    .OfType<GradientStopColor>()
                    .ToArray();
                if (colors.Length > 0)
                    stops[index] = colors;
            }
            index++;
        }
        return stops;
    }

    /// <summary>The sheet's cells whose format fills with a gradient, by address.</summary>
    public static IReadOnlyDictionary<string, GradientStopColor[]> Cells(
        Worksheet worksheet, IReadOnlyDictionary<uint, GradientStopColor[]> styleStops, CancellationToken cancellationToken)
    {
        var cells = new Dictionary<string, GradientStopColor[]>(StringComparer.OrdinalIgnoreCase);
        if (styleStops.Count == 0)
            return cells;
        var index = 0;
        foreach (var cell in worksheet.GetFirstChild<SheetData>()?.Descendants<Cell>() ?? [])
        {
            if ((index++ & 4095) == 0)
                cancellationToken.ThrowIfCancellationRequested();
            if (cell.StyleIndex?.Value is { } style && styleStops.TryGetValue(style, out var stops)
                && cell.CellReference?.Value is { } address)
                cells[address] = stops;
        }
        return cells;
    }

    private static GradientStopColor? StopColor(Color color) =>
        color.Theme?.Value is { } theme ? new(null, theme, color.Tint?.Value ?? 0, null)
        : color.Rgb?.Value is { } rgb ? new(rgb, null, color.Tint?.Value ?? 0, null)
        : color.Indexed?.Value is { } indexed ? new(null, null, 0, indexed)
        : null;
}

/// <summary>One stop's colour as the file saves it: an ARGB value, a theme colour with its tint, or a palette index.</summary>
internal sealed record GradientStopColor(string? Argb, uint? Theme, double Tint, uint? Indexed);
