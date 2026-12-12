using System.Globalization;
using CellTrace.Domain.Workbooks;
using ClosedXML.Excel;

namespace CellTrace.Infrastructure.Excel;

/// <summary>
/// Reads the fill, font and borders of one sheet's cells, and numbers each distinct look so that a cell
/// carries only that number. Theme colours are resolved with their tint, as Excel draws them, and a colour the
/// number format gives the value, such as red for negative numbers, takes the font colour's place.
/// </summary>
/// <param name="gradients">The sheet's cells filled with a gradient, which ClosedXML does not read, by address.</param>
/// <param name="tables">The sheet's table styles, which colour a table's cells where the cells set no colour.</param>
/// <param name="usualFontSize">The workbook's usual font size in points, which other sizes are measured against.</param>
/// <param name="conditionals">The sheet's conditional formats, which come before every other colour and font.</param>
/// <param name="usualFontName">The workbook's usual font; a cell names its font only when it uses another.</param>
internal sealed class ExcelCellStyles(
    IXLTheme theme, IReadOnlyDictionary<string, GradientStopColor[]>? gradients = null, ExcelTableStyles? tables = null,
    double usualFontSize = 11, ExcelConditionalFormatting? conditionals = null, string? usualFontName = null)
{
    private static readonly (int R, int G, int B) White = (255, 255, 255);
    private static readonly (int R, int G, int B) Black = (0, 0, 0);
    private readonly Dictionary<CellStyleSnapshot, int> _ids = [];
    private readonly List<CellStyleSnapshot> _styles = [];

    /// <summary>The looks numbered so far, in number order; none when every cell looks plain.</summary>
    public CellStyleSnapshot[]? Styles => _styles.Count == 0 ? null : [.. _styles];

    /// <summary>The number of the cell's look, or none for a plain cell.</summary>
    public int? Id(IXLCell cell)
    {
        var gradient = gradients?.GetValueOrDefault(cell.Address.ToString()!);
        // Never read Value for a formula: it can calculate instead of giving the saved result.
        var value = cell.HasFormula ? cell.CachedValue : cell.Value;
        var format = cell.Style.NumberFormat;
        var numberColor = ExcelNumberFormatColor.For(ExcelCellFormatter.Code(format.Format, format.NumberFormatId), value);
        var conditional = conditionals?.For(cell, value, StopColor);
        var look = WithBorders(Read(cell.Style, gradient, numberColor, tables?.For(cell), conditional) ?? new CellStyleSnapshot(), cell);
        return Plain(look) ? null : Number(look);
    }

    /// <summary>
    /// The number of a cell's fill and borders when it has no value, such as an input box: the font does not show
    /// without text.
    /// </summary>
    public int? BlankId(IXLCell cell)
    {
        var gradient = gradients?.GetValueOrDefault(cell.Address.ToString()!);
        var look = WithBorders(new CellStyleSnapshot(Read(cell.Style, gradient, null, tables?.For(cell), null)?.Fill), cell);
        return Plain(look) ? null : Number(look);
    }

    /// <summary>
    /// The number of a whole row's or column's look for its empty cells: its fill and borders, as for an empty cell.
    /// </summary>
    public int? LineId(IXLStyle style)
    {
        var border = style.Border;
        var look = new CellStyleSnapshot(Read(style, null, null, null, null)?.Fill,
            Top: Side(border.TopBorder, border.TopBorderColor), Right: Side(border.RightBorder, border.RightBorderColor),
            Bottom: Side(border.BottomBorder, border.BottomBorderColor), Left: Side(border.LeftBorder, border.LeftBorderColor));
        return Plain(look) ? null : Number(look);
    }

    private static bool Plain(CellStyleSnapshot look) => look == new CellStyleSnapshot();

    /// <summary>
    /// The cell's borders. A merged area is drawn from its first cell, so it takes its right edge from the area's
    /// top-right cell and its bottom edge from the bottom-left one, where Excel keeps them.
    /// </summary>
    private CellStyleSnapshot WithBorders(CellStyleSnapshot look, IXLCell cell)
    {
        var border = cell.Style.Border;
        var (right, bottom) = (border, border);
        if (cell.IsMerged() && cell.MergedRange() is { } merge)
        {
            right = merge.FirstRow().LastCell().Style.Border;
            bottom = merge.LastRow().FirstCell().Style.Border;
        }
        return look with
        {
            Top = Side(border.TopBorder, border.TopBorderColor),
            Right = Side(right.RightBorder, right.RightBorderColor),
            Bottom = Side(bottom.BottomBorder, bottom.BottomBorderColor),
            Left = Side(border.LeftBorder, border.LeftBorderColor),
            DiagonalUp = border.DiagonalUp ? Side(border.DiagonalBorder, border.DiagonalBorderColor) : null,
            DiagonalDown = border.DiagonalDown ? Side(border.DiagonalBorder, border.DiagonalBorderColor) : null,
        };
    }

    private CellBorderSnapshot? Side(XLBorderStyleValues line, XLColor color)
    {
        var (width, kind) = line switch
        {
            XLBorderStyleValues.None => (0, ""),
            XLBorderStyleValues.Medium => (2, "solid"),
            XLBorderStyleValues.Thick => (3, "solid"),
            XLBorderStyleValues.Double => (3, "double"),
            XLBorderStyleValues.Dotted or XLBorderStyleValues.Hair => (1, "dotted"),
            XLBorderStyleValues.Dashed or XLBorderStyleValues.DashDot or XLBorderStyleValues.DashDotDot => (1, "dashed"),
            XLBorderStyleValues.MediumDashed or XLBorderStyleValues.MediumDashDot or XLBorderStyleValues.MediumDashDotDot
                or XLBorderStyleValues.SlantDashDot => (2, "dashed"),
            _ => (1, "solid"),
        };
        // A border's automatic colour is black.
        return width == 0 ? null : new(width, kind, Format(Rgb(color) ?? Black));
    }

    private int Number(CellStyleSnapshot style)
    {
        if (!_ids.TryGetValue(style, out var id))
        {
            id = _styles.Count;
            _ids.Add(style, id);
            _styles.Add(style);
        }
        return id;
    }

    /// <param name="numberColor">The colour the number format gives the value, which Excel shows over the font's.</param>
    /// <param name="table">The table style's look for the cell; the cell's own fill and text colour come first.</param>
    /// <param name="conditional">What the conditional formats give the cell, which Excel shows over all the rest.</param>
    private CellStyleSnapshot? Read(IXLStyle style, GradientStopColor[]? gradient, (int R, int G, int B)? numberColor,
        TableCellLook? table, ConditionalLook? conditional)
    {
        var fill = conditional?.Fill ?? (gradient is null ? FillColor(style.Fill) : Average(gradient.Select(StopColor)))
            ?? (table?.Fill is { } tableFill ? Rgb(tableFill) : null);
        // Black is the font's usual colour, so it gives way to the table's text colour.
        var ownFont = Rgb(style.Font.FontColor);
        var fontColor = conditional?.FontColor ?? numberColor ?? (ownFont is { } own && own != Black ? own : ((int R, int G, int B)?)null)
            ?? (table?.FontColor is { } tableFont ? Rgb(tableFont) : null);
        var font = style.Font;
        bool? bold = conditional?.Bold ?? (font.Bold || table?.Bold == true) ? true : null;
        var shownFill = fill is { } f && f != White ? Format(f) : null;
        var shownFont = fontColor is { } c && c != Black ? Format(c) : null;
        var scale = usualFontSize > 0 ? Math.Round(font.FontSize / usualFontSize, 2) : 1;
        var look = new CellStyleSnapshot(shownFill, shownFont, bold,
            conditional?.Italic ?? font.Italic ? true : null,
            conditional?.Underline ?? font.Underline != XLFontUnderlineValues.None ? true : null,
            conditional?.Strikethrough ?? font.Strikethrough ? true : null,
            scale is > 0 and not 1 ? scale : null,
            Bar: conditional?.Bar is { } bar ? new CellBarSnapshot(bar.Length, Format(bar.Color)) : null,
            FontName: usualFontName is not null && !string.IsNullOrWhiteSpace(font.FontName)
                && !string.Equals(font.FontName, usualFontName, StringComparison.OrdinalIgnoreCase) ? font.FontName : null);
        return Plain(look) ? null : look;
    }

    /// <summary>
    /// The fill's colour. A pattern mixes its pattern colour into its background by how much of the cell the
    /// pattern covers, which is how it reads from a distance.
    /// </summary>
    private (int R, int G, int B)? FillColor(IXLFill fill)
    {
        if (fill.PatternType == XLFillPatternValues.None)
            return null;
        if (fill.PatternType == XLFillPatternValues.Solid)
            return Rgb(fill.BackgroundColor);
        var background = Rgb(fill.BackgroundColor) ?? White;
        var pattern = Rgb(fill.PatternColor) ?? Black;
        return Mix(background, pattern, PatternCoverage(fill.PatternType));
    }

    private static double PatternCoverage(XLFillPatternValues pattern) => pattern switch
    {
        XLFillPatternValues.DarkGray => 0.75,
        XLFillPatternValues.LightGray => 0.25,
        XLFillPatternValues.Gray125 => 0.125,
        XLFillPatternValues.Gray0625 => 0.0625,
        XLFillPatternValues.LightHorizontal or XLFillPatternValues.LightVertical or XLFillPatternValues.LightDown
            or XLFillPatternValues.LightUp or XLFillPatternValues.LightGrid or XLFillPatternValues.LightTrellis => 0.25,
        // Medium gray and the dark stripes, grids and trellises cover about half the cell.
        _ => 0.5,
    };

    private static (int R, int G, int B) Mix((int R, int G, int B) under, (int R, int G, int B) over, double share) =>
        ((int)Math.Round(under.R + (over.R - under.R) * share),
            (int)Math.Round(under.G + (over.G - under.G) * share),
            (int)Math.Round(under.B + (over.B - under.B) * share));

    /// <summary>A gradient is shown as the average of its stops' colours.</summary>
    private static (int R, int G, int B)? Average(IEnumerable<(int R, int G, int B)?> colors)
    {
        var known = colors.OfType<(int R, int G, int B)>().ToArray();
        return known.Length == 0
            ? null
            : ((int)Math.Round(known.Average(c => c.R)), (int)Math.Round(known.Average(c => c.G)),
                (int)Math.Round(known.Average(c => c.B)));
    }

    private (int R, int G, int B)? StopColor(GradientStopColor stop) => Rgb(
        stop.Theme is { } themeIndex ? XLColor.FromTheme((XLThemeColor)themeIndex, stop.Tint)
        : stop.Argb is { } argb && int.TryParse(argb, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var value)
            ? XLColor.FromArgb(argb.Length <= 6 ? value | unchecked((int)0xFF000000) : value)
        : stop.Indexed is { } indexed ? XLColor.FromIndex((int)indexed)
        : XLColor.NoColor);

    /// <summary>The colour's red, green and blue; none for no colour or Excel's automatic colour.</summary>
    private (int R, int G, int B)? Rgb(XLColor color)
    {
        if (!color.HasValue)
            return null;
        switch (color.ColorType)
        {
            case XLColorType.Theme:
                var themed = theme.ResolveThemeColor(color.ThemeColor);
                return themed.ColorType == XLColorType.Color
                    ? Tinted(themed.Color.R, themed.Color.G, themed.Color.B, color.ThemeTint)
                    : null;
            case XLColorType.Indexed when color.Indexed is 64 or 65:
                // The system foreground and background: Excel's automatic colours.
                return null;
            default:
                var value = color.Color;
                return value.A == 0 ? null : (value.R, value.G, value.B);
        }
    }

    private static string Format((int R, int G, int B) rgb) =>
        string.Create(CultureInfo.InvariantCulture, $"#{rgb.R:X2}{rgb.G:X2}{rgb.B:X2}");

    /// <summary>
    /// Excel's tint: a negative tint darkens the colour's lightness by that share, a positive one lightens it
    /// towards white by that share.
    /// </summary>
    internal static (int R, int G, int B) Tinted(int red, int green, int blue, double tint)
    {
        if (tint == 0)
            return (red, green, blue);
        var (hue, lightness, saturation) = ToHls(red / 255.0, green / 255.0, blue / 255.0);
        lightness = tint < 0 ? lightness * (1 + tint) : lightness * (1 - tint) + tint;
        var (r, g, b) = FromHls(hue, Math.Clamp(lightness, 0, 1), saturation);
        return ((int)Math.Round(r * 255), (int)Math.Round(g * 255), (int)Math.Round(b * 255));
    }

    private static (double H, double L, double S) ToHls(double r, double g, double b)
    {
        var max = Math.Max(r, Math.Max(g, b));
        var min = Math.Min(r, Math.Min(g, b));
        var lightness = (max + min) / 2;
        if (max == min)
            return (0, lightness, 0);
        var delta = max - min;
        var saturation = lightness > 0.5 ? delta / (2 - max - min) : delta / (max + min);
        var hue = max == r ? (g - b) / delta + (g < b ? 6 : 0)
            : max == g ? (b - r) / delta + 2
            : (r - g) / delta + 4;
        return (hue / 6, lightness, saturation);
    }

    private static (double R, double G, double B) FromHls(double hue, double lightness, double saturation)
    {
        if (saturation == 0)
            return (lightness, lightness, lightness);
        var q = lightness < 0.5 ? lightness * (1 + saturation) : lightness + saturation - lightness * saturation;
        var p = 2 * lightness - q;
        return (Channel(p, q, hue + 1.0 / 3), Channel(p, q, hue), Channel(p, q, hue - 1.0 / 3));
    }

    private static double Channel(double p, double q, double t)
    {
        if (t < 0) t += 1;
        if (t > 1) t -= 1;
        return t < 1.0 / 6 ? p + (q - p) * 6 * t
            : t < 0.5 ? q
            : t < 2.0 / 3 ? p + (q - p) * (2.0 / 3 - t) * 6
            : p;
    }
}
