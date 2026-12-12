using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellTrace.Infrastructure.Excel;

/// <summary>
/// The workbook's differential formats (dxf): the parts of a format that a conditional format or a part of a custom
/// table style sets over a cell's own. ClosedXML reads them without telling which parts are set.
/// </summary>
internal static class ExcelDifferentialFormats
{
    /// <summary>The workbook's differential formats, by their number in the file.</summary>
    public static DifferentialLook[] Read(WorkbookPart workbook) =>
        workbook.WorkbookStylesPart?.Stylesheet?.DifferentialFormats?.Elements<DifferentialFormat>()
            .Select(Look).ToArray() ?? [];

    private static DifferentialLook Look(DifferentialFormat format)
    {
        var font = format.Font;
        var fill = format.Fill?.PatternFill;
        // A differential format's solid fill keeps its colour as the background colour; the pattern colour is a fallback.
        var fillColour = fill is null || fill.PatternType?.Value == PatternValues.None ? null
            : Colour(fill.BackgroundColor) ?? Colour(fill.ForegroundColor);
        return new(fillColour, Colour(font?.Color),
            font?.Bold is { } bold ? bold.Val?.Value ?? true : null,
            font?.Italic is { } italic ? italic.Val?.Value ?? true : null,
            font?.Underline is { } underline ? underline.Val?.Value != UnderlineValues.None : null,
            font?.Strike is { } strike ? strike.Val?.Value ?? true : null);
    }

    /// <summary>A colour as the file writes it: a theme colour with its tint, an ARGB value or an indexed colour.</summary>
    public static GradientStopColor? Colour(ColorType? color) =>
        color is null ? null
        : color.Theme?.Value is { } themeIndex ? new(null, themeIndex, color.Tint?.Value ?? 0, null)
        : color.Rgb?.Value is { } argb ? new(argb, null, color.Tint?.Value ?? 0, null)
        : color.Indexed?.Value is { } index ? new(null, null, 0, index)
        : null;
}

/// <summary>What a differential format sets; an absent part leaves the cell's own.</summary>
internal sealed record DifferentialLook(
    GradientStopColor? Fill, GradientStopColor? FontColor, bool? Bold, bool? Italic, bool? Underline, bool? Strikethrough);
