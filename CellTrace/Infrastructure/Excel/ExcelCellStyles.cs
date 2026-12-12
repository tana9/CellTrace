using CellTrace.Domain.Workbooks;
using ClosedXML.Excel;

namespace CellTrace.Infrastructure.Excel;

/// <summary>
/// Works out the look Excel draws for one sheet's cells: their fill, font and borders, with the table style, the
/// number format's colour (such as red for negative numbers) and the conditional formats laid over the cell's own
/// format in Excel's order. Each look gets a number from <see cref="CellLookNumbers"/>.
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
    private readonly ExcelColors _colors = new(theme);
    private readonly CellLookNumbers _numbers = new();

    /// <summary>The looks numbered so far, in number order; none when every cell looks plain.</summary>
    public CellStyleSnapshot[]? Styles => _numbers.Looks;

    /// <summary>The number of the cell's look, or none for a plain cell.</summary>
    public int? Id(IXLCell cell)
    {
        var gradient = gradients?.GetValueOrDefault(cell.Address.ToString()!);
        // Never read Value for a formula: it can calculate instead of giving the saved result.
        var value = cell.HasFormula ? cell.CachedValue : cell.Value;
        var format = cell.Style.NumberFormat;
        var numberColor = ExcelNumberFormatColor.For(ExcelCellFormatter.Code(format.Format, format.NumberFormatId), value);
        var conditional = conditionals?.For(cell, value, _colors.Rgb);
        return _numbers.Number(WithBorders(Read(cell.Style, gradient, numberColor, tables?.For(cell), conditional) ?? new CellStyleSnapshot(), cell));
    }

    /// <summary>
    /// The number of a cell's fill and borders when it has no value, such as an input box: the font does not show
    /// without text.
    /// </summary>
    public int? BlankId(IXLCell cell)
    {
        var gradient = gradients?.GetValueOrDefault(cell.Address.ToString()!);
        return _numbers.Number(WithBorders(new CellStyleSnapshot(Read(cell.Style, gradient, null, tables?.For(cell), null)?.Fill), cell));
    }

    /// <summary>
    /// The number of a whole row's or column's look for its empty cells: its fill and borders, as for an empty cell.
    /// </summary>
    public int? LineId(IXLStyle style)
    {
        var border = style.Border;
        return _numbers.Number(new CellStyleSnapshot(Read(style, null, null, null, null)?.Fill,
            Top: Side(border.TopBorder, border.TopBorderColor), Right: Side(border.RightBorder, border.RightBorderColor),
            Bottom: Side(border.BottomBorder, border.BottomBorderColor), Left: Side(border.LeftBorder, border.LeftBorderColor)));
    }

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
        return width == 0 ? null : new(width, kind, ExcelColors.Format(_colors.Rgb(color) ?? ExcelColors.Black));
    }

    /// <param name="numberColor">The colour the number format gives the value, which Excel shows over the font's.</param>
    /// <param name="table">The table style's look for the cell; the cell's own fill and text colour come first.</param>
    /// <param name="conditional">What the conditional formats give the cell, which Excel shows over all the rest.</param>
    private CellStyleSnapshot? Read(IXLStyle style, GradientStopColor[]? gradient, (int R, int G, int B)? numberColor,
        TableCellLook? table, ConditionalLook? conditional)
    {
        var fill = conditional?.Fill ?? (gradient is null ? _colors.Fill(style.Fill) : _colors.Gradient(gradient))
            ?? (table?.Fill is { } tableFill ? _colors.Rgb(tableFill) : null);
        // Black is the font's usual colour, so it gives way to the table's text colour.
        var ownFont = _colors.Rgb(style.Font.FontColor);
        var fontColor = conditional?.FontColor ?? numberColor ?? (ownFont is { } own && own != ExcelColors.Black ? own : ((int R, int G, int B)?)null)
            ?? (table?.FontColor is { } tableFont ? _colors.Rgb(tableFont) : null);
        var font = style.Font;
        bool? bold = conditional?.Bold ?? (font.Bold || table?.Bold == true) ? true : null;
        var shownFill = fill is { } f && f != ExcelColors.White ? ExcelColors.Format(f) : null;
        var shownFont = fontColor is { } c && c != ExcelColors.Black ? ExcelColors.Format(c) : null;
        var scale = usualFontSize > 0 ? Math.Round(font.FontSize / usualFontSize, 2) : 1;
        var look = new CellStyleSnapshot(shownFill, shownFont, bold,
            conditional?.Italic ?? font.Italic ? true : null,
            conditional?.Underline ?? font.Underline != XLFontUnderlineValues.None ? true : null,
            conditional?.Strikethrough ?? font.Strikethrough ? true : null,
            scale is > 0 and not 1 ? scale : null,
            Bar: conditional?.Bar is { } bar ? new CellBarSnapshot(bar.Length, ExcelColors.Format(bar.Color)) : null,
            FontName: usualFontName is not null && !string.IsNullOrWhiteSpace(font.FontName)
                && !string.Equals(font.FontName, usualFontName, StringComparison.OrdinalIgnoreCase) ? font.FontName : null);
        return CellLookNumbers.IsPlain(look) ? null : look;
    }
}
