using ClosedXML.Excel;
using TableStyleValues = DocumentFormat.OpenXml.Spreadsheet.TableStyleValues;

namespace CellTrace.Infrastructure.Excel;

/// <summary>
/// The colours Excel's built-in table styles give the cells of a table: the header row, the stripes of the data
/// rows, and the totals row. A table style is not saved on its cells, so a reader of cell formats alone sees none.
/// </summary>
/// <remarks>
/// The built-in styles come in groups of seven: the first in black and grays, the other six in the theme's accents 1
/// to 6. Each group draws its parts in the same tints of its colour, read from what Excel draws for each style.
/// Grays use their own tints, as Excel's do. A custom table style is read from the workbook: each part it sets, from
/// the whole table to stripes, the first and last columns, the header and the totals row, goes over the one before.
/// </remarks>
internal sealed class ExcelTableStyles
{
    private readonly IStyledTable[] _tables;

    public ExcelTableStyles(IXLWorksheet sheet, IReadOnlyDictionary<string, CustomTableStyle>? custom = null)
    {
        _tables = [.. sheet.Tables.Select(table => Styled(table, custom)).OfType<IStyledTable>()];
    }

    private static IStyledTable? Styled(IXLTable table, IReadOnlyDictionary<string, CustomTableStyle>? custom) =>
        table.Theme?.Name is { } name && custom?.GetValueOrDefault(name) is { } own ? new CustomTable(table, own)
        : Look(table.Theme?.Name) is { } look ? new StyledTable(table, look.Spec, look.Hue, look.Pair)
        : null;

    /// <summary>The cells of the styled tables, including empty ones, which show the table's stripes too.</summary>
    public IEnumerable<IXLCell> Cells() => _tables.SelectMany(table => table.Table.AsRange().Cells());

    /// <summary>The table style's look for the cell; none outside a styled table.</summary>
    public TableCellLook? For(IXLCell cell)
    {
        var row = cell.Address.RowNumber;
        var column = cell.Address.ColumnNumber;
        foreach (var styled in _tables)
        {
            var address = styled.Table.RangeAddress;
            if (row < address.FirstAddress.RowNumber || row > address.LastAddress.RowNumber
                || column < address.FirstAddress.ColumnNumber || column > address.LastAddress.ColumnNumber)
                continue;
            return styled.Look(row, column);
        }
        return null;
    }

    private static (Spec Spec, XLThemeColor Hue, XLThemeColor Pair)? Look(string? name)
    {
        if (name is null || !name.StartsWith("TableStyle", StringComparison.Ordinal))
            return null;
        var (family, number) = name["TableStyle".Length..] switch
        {
            var rest when rest.StartsWith("Light", StringComparison.Ordinal) => ("Light", rest[5..]),
            var rest when rest.StartsWith("Medium", StringComparison.Ordinal) => ("Medium", rest[6..]),
            var rest when rest.StartsWith("Dark", StringComparison.Ordinal) => ("Dark", rest[4..]),
            _ => ("", ""),
        };
        if (!int.TryParse(number, out var n) || n < 1)
            return null;
        var group = (n - 1) / 7;
        var hue = Hue((n - 1) % 7);
        return (family, group) switch
        {
            ("Light", 0) => (LightStriped, hue, hue),
            ("Light", 1) => (LightHeaded, hue, hue),
            ("Light", 2) => (LightGrid, hue, hue),
            ("Medium", 0) => (MediumStriped, hue, hue),
            ("Medium", 1) => (MediumBanded, hue, hue),
            ("Medium", 2) => (MediumGray, hue, hue),
            ("Medium", 3) => (MediumTinted, hue, hue),
            ("Dark", 0) => (DarkFilled, hue, hue),
            // Dark 8 to 11 pair two accents: 2 with 1, 4 with 3, 6 with 5.
            ("Dark", 1) when n <= 11 => (DarkPaired, Hue(n == 8 ? 0 : (n - 8) * 2 - 1), Hue(n == 8 ? 0 : (n - 8) * 2)),
            _ => null,
        };
    }

    private static XLThemeColor Hue(int index) => index switch
    {
        0 => XLThemeColor.Text1,
        1 => XLThemeColor.Accent1,
        2 => XLThemeColor.Accent2,
        3 => XLThemeColor.Accent3,
        4 => XLThemeColor.Accent4,
        5 => XLThemeColor.Accent5,
        _ => XLThemeColor.Accent6,
    };

    // A tone of the group's colour: the tint for an accent and, for the gray group, the tint of black.
    private static Tone Of(double accentTint, double grayTint) => new(Tones.Group, accentTint, grayTint);
    private static readonly Tone Pair = new(Tones.Pair, 0, 0);
    private static readonly Tone Black = new(Tones.Black, 0, 0);
    private static readonly Tone White = new(Tones.White, 0, 0);
    private static readonly Tone LightGray = new(Tones.Black, 0.85, 0.85);

    private static readonly Spec LightStriped = new(null, Of(-0.25, 0), true, null, Of(0.8, 0.85), Of(-0.25, 0), null, Of(-0.25, 0), true);
    private static readonly Spec LightHeaded = new(Of(0, 0), White, true, null, null, null, null, null, true);
    private static readonly Spec LightGrid = new(null, null, true, null, Of(0.8, 0.85), null, null, null, true);
    private static readonly Spec MediumStriped = new(Of(0, 0), White, true, null, Of(0.8, 0.85), null, null, null, true);
    private static readonly Spec MediumBanded = new(Of(0, 0), White, true, Of(0.8, 0.85), Of(0.6, 0.65), null, Of(0, 0), White, true);
    private static readonly Spec MediumGray = new(Of(0, 0), White, true, null, LightGray, null, null, null, false);
    private static readonly Spec MediumTinted = new(Of(0.8, 0.85), null, true, Of(0.8, 0.85), Of(0.6, 0.65), null, Of(0.8, 0.85), null, true);
    private static readonly Spec DarkFilled = new(Black, White, true, Of(0, 0.45), Of(-0.25, 0.25), White, Of(-0.5, 0.15), White, true);
    private static readonly Spec DarkPaired = new(Pair, White, false, Of(0.8, 0.85), Of(0.6, 0.65), null, Of(0.8, 0.85), null, true);

    private enum Tones { Group, Pair, Black, White }

    private sealed record Tone(Tones Kind, double AccentTint, double GrayTint);

    /// <param name="Whole">The fill of every data row; the stripe goes over it on every other row.</param>
    private sealed record Spec(
        Tone? HeaderFill, Tone? HeaderText, bool HeaderBold,
        Tone? Whole, Tone? Stripe, Tone? BodyText,
        Tone? TotalsFill, Tone? TotalsText, bool TotalsBold);

    private interface IStyledTable
    {
        IXLTable Table { get; }
        TableCellLook Look(int row, int column);
    }

    /// <summary>A table in a custom style: each part of the style that covers the cell, in Excel's order.</summary>
    private sealed record CustomTable(IXLTable Table, CustomTableStyle Style) : IStyledTable
    {
        public TableCellLook Look(int row, int column)
        {
            var address = Table.RangeAddress;
            var (top, bottom) = (address.FirstAddress.RowNumber, address.LastAddress.RowNumber);
            var (left, right) = (address.FirstAddress.ColumnNumber, address.LastAddress.ColumnNumber);
            var header = Table.ShowHeaderRow && row == top;
            var totals = Table.ShowTotalsRow && row == bottom;
            var parts = new List<TableStyleValues> { TableStyleValues.WholeTable };
            if (!header && !totals)
            {
                if (Table.ShowColumnStripes)
                    parts.Add(Stripe(column - left, TableStyleValues.FirstColumnStripe, TableStyleValues.SecondColumnStripe));
                if (Table.ShowRowStripes)
                    parts.Add(Stripe(row - top - (Table.ShowHeaderRow ? 1 : 0), TableStyleValues.FirstRowStripe, TableStyleValues.SecondRowStripe));
            }
            if (Table.EmphasizeFirstColumn && column == left) parts.Add(TableStyleValues.FirstColumn);
            if (Table.EmphasizeLastColumn && column == right) parts.Add(TableStyleValues.LastColumn);
            if (header) parts.Add(TableStyleValues.HeaderRow);
            if (totals) parts.Add(TableStyleValues.TotalRow);

            XLColor? fill = null, font = null;
            var bold = false;
            foreach (var part in parts)
            {
                if (Style.Parts.GetValueOrDefault(part) is not { Format: var format })
                    continue;
                fill = Color(format.Fill) ?? fill;
                font = Color(format.FontColor) ?? font;
                bold = format.Bold ?? bold;
            }
            return new(fill, font, bold);
        }

        /// <summary>Which stripe a row or column takes, counting each stripe's size from the first data row or column.</summary>
        private TableStyleValues Stripe(int offset, TableStyleValues first, TableStyleValues second)
        {
            var (firstSize, secondSize) = (Style.Parts.GetValueOrDefault(first)?.Size ?? 1, Style.Parts.GetValueOrDefault(second)?.Size ?? 1);
            return offset % (firstSize + secondSize) < firstSize ? first : second;
        }

        private static XLColor? Color(GradientStopColor? colour) =>
            colour is null ? null
            : colour.Theme is { } theme ? XLColor.FromTheme((XLThemeColor)theme, colour.Tint)
            : colour.Argb is { Length: 8 } argb ? XLColor.FromHtml("#" + argb)
            : colour.Indexed is { } index ? XLColor.FromIndex((int)index)
            : null;
    }

    private sealed record StyledTable(IXLTable Table, Spec Spec, XLThemeColor Hue, XLThemeColor PairHue) : IStyledTable
    {
        public TableCellLook Look(int row, int column)
        {
            var address = Table.RangeAddress;
            var bold = (Table.EmphasizeFirstColumn && column == address.FirstAddress.ColumnNumber)
                || (Table.EmphasizeLastColumn && column == address.LastAddress.ColumnNumber);
            if (Table.ShowHeaderRow && row == address.FirstAddress.RowNumber)
                return new(Color(Spec.HeaderFill), Color(Spec.HeaderText), Spec.HeaderBold || bold);
            if (Table.ShowTotalsRow && row == address.LastAddress.RowNumber)
                return new(Color(Spec.TotalsFill), Color(Spec.TotalsText), Spec.TotalsBold || bold);

            // The first data row, and every other one after it, takes the stripe.
            var firstData = address.FirstAddress.RowNumber + (Table.ShowHeaderRow ? 1 : 0);
            var striped = Table.ShowRowStripes
                ? (row - firstData) % 2 == 0
                : Table.ShowColumnStripes && (column - address.FirstAddress.ColumnNumber) % 2 == 0;
            var fill = striped && Spec.Stripe is not null ? Spec.Stripe : Spec.Whole;
            return new(Color(fill), Color(Spec.BodyText), bold);
        }

        private XLColor? Color(Tone? tone) => tone?.Kind switch
        {
            null => null,
            Tones.Black => tone.GrayTint == 0 ? XLColor.FromTheme(XLThemeColor.Text1) : XLColor.FromTheme(XLThemeColor.Text1, tone.GrayTint),
            Tones.White => XLColor.FromTheme(XLThemeColor.Background1),
            Tones.Pair => XLColor.FromTheme(PairHue),
            _ when Hue == XLThemeColor.Text1 => XLColor.FromTheme(Hue, tone.GrayTint),
            _ => XLColor.FromTheme(Hue, tone.AccentTint),
        };
    }
}

/// <summary>What a table style gives one cell: its fill and text colour, none where it leaves them, and bold.</summary>
internal sealed record TableCellLook(XLColor? Fill, XLColor? FontColor, bool Bold);
