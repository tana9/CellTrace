using System.Globalization;
using CellTrace.Domain.Workbooks;
using ClosedXML.Excel;

namespace CellTrace.Infrastructure.Excel;

/// <summary>
/// Reads the fill, font colour and bold of one sheet's cells, and numbers each distinct look so that a cell
/// carries only that number. Theme colours are resolved with their tint, as Excel draws them.
/// </summary>
internal sealed class ExcelCellStyles(IXLTheme theme)
{
    private const string White = "#FFFFFF";
    private const string Black = "#000000";
    private readonly Dictionary<CellStyleSnapshot, int> _ids = [];
    private readonly List<CellStyleSnapshot> _styles = [];

    /// <summary>The looks numbered so far, in number order; none when every cell looks plain.</summary>
    public CellStyleSnapshot[]? Styles => _styles.Count == 0 ? null : [.. _styles];

    /// <summary>The number of the cell's look, or none for a plain cell.</summary>
    public int? Id(IXLCell cell)
    {
        if (Read(cell.Style) is not { } style)
            return null;
        if (!_ids.TryGetValue(style, out var id))
        {
            id = _styles.Count;
            _ids.Add(style, id);
            _styles.Add(style);
        }
        return id;
    }

    private CellStyleSnapshot? Read(IXLStyle style)
    {
        var fill = style.Fill.PatternType == XLFillPatternValues.None ? null : Hex(style.Fill.BackgroundColor);
        if (fill == White)
            fill = null;
        var fontColor = Hex(style.Font.FontColor);
        if (fontColor == Black)
            fontColor = null;
        bool? bold = style.Font.Bold ? true : null;
        return fill is null && fontColor is null && bold is null ? null : new(fill, fontColor, bold);
    }

    /// <summary>The colour as #RRGGBB; none for no colour or Excel's automatic colour.</summary>
    private string? Hex(XLColor color)
    {
        if (!color.HasValue)
            return null;
        switch (color.ColorType)
        {
            case XLColorType.Theme:
                var themed = theme.ResolveThemeColor(color.ThemeColor);
                return themed.ColorType == XLColorType.Color
                    ? Format(Tinted(themed.Color.R, themed.Color.G, themed.Color.B, color.ThemeTint))
                    : null;
            case XLColorType.Indexed when color.Indexed is 64 or 65:
                // The system foreground and background: Excel's automatic colours.
                return null;
            default:
                var value = color.Color;
                return value.A == 0 ? null : Format((value.R, value.G, value.B));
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
