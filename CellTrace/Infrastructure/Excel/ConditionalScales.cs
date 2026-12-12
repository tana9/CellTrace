namespace CellTrace.Infrastructure.Excel;

/// <summary>Where a number falls on a colour scale or a data bar, measured against the numbers of the rule's cells.</summary>
internal static class ConditionalScales
{
    /// <summary>The scale's colour for the number; none when the rule has no numbers or a colour cannot be read.</summary>
    public static (int R, int G, int B)? Colour(ColourScale scale, double value, double[] numbers,
        Func<GradientStopColor, (int R, int G, int B)?> resolve)
    {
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
            return ExcelColors.Mix(colours[i - 1]!.Value, colours[i]!.Value, share);
        }
        return colours[^1];
    }

    /// <summary>The bar's length in percent of the cell and its colour.</summary>
    public static (int, (int R, int G, int B))? Bar(DataBarRule bar, double value, double[] numbers,
        Func<GradientStopColor, (int R, int G, int B)?> resolve)
    {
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
