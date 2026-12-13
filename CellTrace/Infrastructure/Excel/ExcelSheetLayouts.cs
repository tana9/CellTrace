using CellTrace.Domain.Workbooks;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellTrace.Infrastructure.Excel;

/// <summary>
/// A sheet's column widths, row heights and whole-row and whole-column formats, read from the file: ClosedXML does not
/// tell an explicit width or height from a default one.
/// </summary>
internal static class ExcelSheetLayouts
{
    public static SheetLayout Read(Worksheet worksheet, CancellationToken cancellationToken) =>
        new(ReadColumnLayout(worksheet, cancellationToken), ReadRowLayout(worksheet, cancellationToken),
            ReadLineFormats(worksheet, cancellationToken), ReadFrozenPanes(worksheet));

    /// <summary>
    /// The rows and columns Excel keeps in view (Freeze Panes), from the first sheet view. A split that is not frozen
    /// can be dragged in Excel and is left out.
    /// </summary>
    private static FrozenPanes ReadFrozenPanes(Worksheet worksheet)
    {
        var pane = worksheet.SheetViews?.GetFirstChild<SheetView>()?.Pane;
        var state = pane?.State?.Value;
        if (pane is null || (state != PaneStateValues.Frozen && state != PaneStateValues.FrozenSplit))
            return FrozenPanes.None;
        static int Count(double? split, int last) => split is > 0 ? (int)Math.Min(Math.Floor(split.Value), last) : 0;
        // xSplit counts the frozen columns and ySplit the frozen rows.
        return new(Count(pane.VerticalSplit?.Value, 1_048_576), Count(pane.HorizontalSplit?.Value, 16_384));
    }

    private static SheetColumnLayout ReadColumnLayout(Worksheet worksheet, CancellationToken cancellationToken)
    {
        var sourceDefaultWidth = worksheet.SheetFormatProperties?.DefaultColumnWidth?.Value;
        var defaultWidth = sourceDefaultWidth ?? 8.43;
        var ranges = new List<ColumnWidthSnapshot>();
        var index = 0;
        foreach (var column in worksheet.Elements<Columns>().SelectMany(columns => columns.Elements<Column>())
                     .OrderBy(column => column.Min?.Value))
        {
            if ((index++ & 255) == 0)
                cancellationToken.ThrowIfCancellationRequested();

            var minimum = column.Min?.Value ?? 0;
            var maximum = column.Max?.Value ?? 0;
            if (minimum is 0 or > 16_384 || maximum < minimum)
                continue;

            var isHidden = column.Hidden?.Value ?? false;
            if (!isHidden && column.Width is null)
                continue;
            var firstColumn = (int)minimum;
            var lastColumn = (int)Math.Min(maximum, 16_384u);
            var width = column.Width?.Value ?? defaultWidth;
            if (!isHidden && width == defaultWidth)
                continue;

            if (ranges.Count > 0
                && ranges[^1].LastColumn + 1 == firstColumn
                && ranges[^1].Width == width
                && ranges[^1].IsHidden == isHidden)
            {
                ranges[^1] = ranges[^1] with { LastColumn = lastColumn };
            }
            else
            {
                ranges.Add(new(firstColumn, lastColumn, width, isHidden));
            }
        }

        return new(defaultWidth, sourceDefaultWidth is not null, [.. ranges]);
    }

    /// <summary>
    /// The rows Excel saved with a height of their own or hidden, in runs. A row Excel sizes to its text has no
    /// custom height and keeps the default, as the viewer does not size rows to their text.
    /// </summary>
    private static SheetRowLayout ReadRowLayout(Worksheet worksheet, CancellationToken cancellationToken)
    {
        var format = worksheet.SheetFormatProperties;
        var defaultHeight = format?.DefaultRowHeight?.Value is > 0 and var saved ? saved : 15;
        var ranges = new List<RowHeightSnapshot>();
        var index = 0;
        foreach (var row in worksheet.GetFirstChild<SheetData>()?.Elements<Row>() ?? [])
        {
            if ((index++ & 1023) == 0)
                cancellationToken.ThrowIfCancellationRequested();

            var rowIndex = row.RowIndex?.Value ?? 0;
            if (rowIndex is 0 or > 1_048_576)
                continue;
            var isHidden = row.Hidden?.Value ?? false;
            var height = row.CustomHeight?.Value == true && row.Height?.Value is > 0 and var custom ? custom : defaultHeight;
            if (!isHidden && height == defaultHeight)
                continue;

            var number = (int)rowIndex;
            if (ranges.Count > 0
                && ranges[^1].LastRow + 1 == number
                && ranges[^1].Height == height
                && ranges[^1].IsHidden == isHidden)
            {
                ranges[^1] = ranges[^1] with { LastRow = number };
            }
            else
            {
                ranges.Add(new(number, number, height, isHidden));
            }
        }

        return new(defaultHeight, [.. ranges]);
    }

    /// <summary>
    /// The rows and columns formatted as a whole, in runs that share one cell format. Excel saves such a format on
    /// the row or column rather than on each of its cells, so empty cells there have no format of their own.
    /// </summary>
    private static SheetLineFormats ReadLineFormats(Worksheet worksheet, CancellationToken cancellationToken)
    {
        var rows = new List<LineFormat>();
        var index = 0;
        foreach (var row in worksheet.GetFirstChild<SheetData>()?.Elements<Row>() ?? [])
        {
            if ((index++ & 1023) == 0)
                cancellationToken.ThrowIfCancellationRequested();
            var rowIndex = row.RowIndex?.Value ?? 0;
            if (row.CustomFormat?.Value != true || row.StyleIndex?.Value is not { } style || style == 0
                || rowIndex is 0 or > 1_048_576)
                continue;
            Extend(rows, (int)rowIndex, (int)rowIndex, style);
        }
        var columns = new List<LineFormat>();
        foreach (var column in worksheet.Elements<Columns>().SelectMany(c => c.Elements<Column>()).OrderBy(c => c.Min?.Value))
        {
            var minimum = column.Min?.Value ?? 0;
            var maximum = column.Max?.Value ?? 0;
            if (column.Style?.Value is not { } style || style == 0 || minimum is 0 or > 16_384 || maximum < minimum)
                continue;
            Extend(columns, (int)minimum, (int)Math.Min(maximum, 16_384u), style);
        }
        return new([.. rows], [.. columns]);
    }

    private static void Extend(List<LineFormat> runs, int first, int last, uint style)
    {
        if (runs.Count > 0 && runs[^1].Last + 1 == first && runs[^1].StyleIndex == style)
            runs[^1] = runs[^1] with { Last = last };
        else
            runs.Add(new(first, last, style));
    }
}

internal sealed record SheetLayout(SheetColumnLayout Columns, SheetRowLayout Rows, SheetLineFormats Formats, FrozenPanes Frozen)
{
    public static readonly SheetLayout Default = new(new(8.43, false, []), new(15, []), new([], []), FrozenPanes.None);
}

/// <summary>The rows at the top and the columns at the left that Excel keeps in view.</summary>
internal sealed record FrozenPanes(int Rows, int Columns)
{
    public static readonly FrozenPanes None = new(0, 0);
}

internal sealed record SheetLineFormats(LineFormat[] Rows, LineFormat[] Columns);

/// <summary>Rows or columns from First to Last that share the cell format numbered StyleIndex in the file.</summary>
internal sealed record LineFormat(int First, int Last, uint StyleIndex);

internal sealed record SheetColumnLayout(double DefaultWidth, bool DefaultWidthIsOpenXml, ColumnWidthSnapshot[] Widths);

internal sealed record SheetRowLayout(double DefaultHeight, RowHeightSnapshot[] Heights);
