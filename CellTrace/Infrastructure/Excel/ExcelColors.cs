using System.Globalization;
using ClosedXML.Excel;

namespace CellTrace.Infrastructure.Excel;

/// <summary>
/// Excel's colours as the red, green and blue Excel draws: theme colours with their tint, patterns and gradients
/// as the single colour they read as from a distance, and the #RRGGBB the viewer takes.
/// </summary>
internal sealed class ExcelColors(IXLTheme theme)
{
    public static readonly (int R, int G, int B) White = (255, 255, 255);
    public static readonly (int R, int G, int B) Black = (0, 0, 0);

    /// <summary>The colour's red, green and blue; none for no colour or Excel's automatic colour.</summary>
    public (int R, int G, int B)? Rgb(XLColor color)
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

    /// <summary>A colour read from the file, which ClosedXML does not read, such as a gradient's stop.</summary>
    public (int R, int G, int B)? Rgb(GradientStopColor stop) => Rgb(
        stop.Theme is { } themeIndex ? XLColor.FromTheme((XLThemeColor)themeIndex, stop.Tint)
        : stop.Argb is { } argb && int.TryParse(argb, NumberStyles.HexNumber, CultureInfo.InvariantCulture, out var value)
            ? XLColor.FromArgb(argb.Length <= 6 ? value | unchecked((int)0xFF000000) : value)
        : stop.Indexed is { } indexed ? XLColor.FromIndex((int)indexed)
        : XLColor.NoColor);

    /// <summary>
    /// The fill's colour. A pattern mixes its pattern colour into its background by how much of the cell the
    /// pattern covers, which is how it reads from a distance.
    /// </summary>
    public (int R, int G, int B)? Fill(IXLFill fill)
    {
        if (fill.PatternType == XLFillPatternValues.None)
            return null;
        if (fill.PatternType == XLFillPatternValues.Solid)
            return Rgb(fill.BackgroundColor);
        var background = Rgb(fill.BackgroundColor) ?? White;
        var pattern = Rgb(fill.PatternColor) ?? Black;
        return Mix(background, pattern, PatternCoverage(fill.PatternType));
    }

    /// <summary>A gradient is shown as the average of its stops' colours.</summary>
    public (int R, int G, int B)? Gradient(IEnumerable<GradientStopColor> stops)
    {
        var known = stops.Select(Rgb).OfType<(int R, int G, int B)>().ToArray();
        return known.Length == 0
            ? null
            : ((int)Math.Round(known.Average(c => c.R)), (int)Math.Round(known.Average(c => c.G)),
                (int)Math.Round(known.Average(c => c.B)));
    }

    /// <summary>The colour a share of the way from one colour to another.</summary>
    public static (int R, int G, int B) Mix((int R, int G, int B) from, (int R, int G, int B) to, double share) =>
        ((int)Math.Round(from.R + (to.R - from.R) * share),
            (int)Math.Round(from.G + (to.G - from.G) * share),
            (int)Math.Round(from.B + (to.B - from.B) * share));

    /// <summary>The colour as #RRGGBB.</summary>
    public static string Format((int R, int G, int B) rgb) =>
        string.Create(CultureInfo.InvariantCulture, $"#{rgb.R:X2}{rgb.G:X2}{rgb.B:X2}");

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
