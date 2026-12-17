using System.Globalization;
using System.IO;
using CellTrace.Application.Workbooks;
using CellTrace.Domain.Workbooks;
using ClosedXML.Excel;
using DocumentFormat.OpenXml.Packaging;

namespace CellTrace.Infrastructure.Excel;

internal sealed class ClosedXmlWorkbookReader : IWorkbookReader
{
    // Excel keeps an open workbook writable, so readers must share write access to open it at all.
    public WorkbookSnapshot Read(string path, CancellationToken cancellationToken = default) =>
        Read(() => new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete),
            Path.GetFileName(path), cancellationToken);

    public WorkbookSnapshot Read(Func<Stream> openStream, string fileName, CancellationToken cancellationToken = default)
    {
        // Read the file once so cells and annotations come from the same saved version.
        var content = WorkbookFileContent.Read(openStream, cancellationToken);
        try
        {
            return ReadPackage(content, fileName, cancellationToken);
        }
        catch (Exception ex) when (ex is InvalidDataException or FileFormatException or OpenXmlPackageException)
        {
            // The ZIP or Open XML package itself is broken; callers only need to know the file is unusable.
            throw WorkbookNotSupportedException.Corrupt(ex);
        }
    }

    private static WorkbookSnapshot ReadPackage(byte[] content, string fileName, CancellationToken cancellationToken)
    {
        // ClosedXML stops on a print area that grows with its data; only its copy of the workbook leaves that out.
        using var input = new MemoryStream(ExcelPrintNames.WithoutUnreadable(content), writable: false);
        using var workbook = new XLWorkbook(input);
        cancellationToken.ThrowIfCancellationRequested();
        // Stop before formula analysis and formatting, the costly part of a huge workbook.
        EnsureWithinCellLimit(workbook);

        var names = ReadNames(workbook);
        var tables = workbook.Worksheets.ToDictionary(sheet => sheet.Name, WorksheetTables.Read, SheetNameComparison.Comparer);
        using var annotationInput = new MemoryStream(content, writable: false);
        var metadata = WorkbookPackageMetadataReader.Read(annotationInput, cancellationToken);
        var analyzer = new FormulaReferenceAnalyzer(workbook.Worksheets.Select(sheet => sheet.Name), names,
            tables.SelectMany(entry => (entry.Value ?? []).Select(table => (entry.Key, table))), metadata.ExternalBooks);
        var cellReader = new ExcelCellReader(analyzer,
            new ExcelCellFormatter(CultureInfo.GetCultureInfo("ja-JP"), workbook.Use1904DateSystem));
        var sheets = workbook.Worksheets.Select(sheet =>
            ReadSheet(sheet, cellReader, metadata.For(sheet.Name), tables[sheet.Name], metadata.TableStyles,
                cancellationToken)).ToArray();
        return new WorkbookSnapshot(fileName, sheets, names, metadata.DefaultFontName, metadata.DefaultFontSize,
            metadata.ManualCalculation, ExcelExternalLinks.Snapshots(metadata.ExternalBooks, sheets));
    }

    private static void EnsureWithinCellLimit(XLWorkbook workbook)
    {
        if (workbook.Worksheets.Sum(sheet => (long)sheet.CellsUsed(XLCellsUsedOptions.Contents).Count())
            > WorkbookLimits.MaximumCellCount)
            throw WorkbookLimits.TooManyCells();
    }

    private static SheetSnapshot ReadSheet(IXLWorksheet sheet, ExcelCellReader cellReader, SheetMetadata metadata,
        TableSnapshot[]? tables, IReadOnlyDictionary<string, CustomTableStyle> customTableStyles,
        CancellationToken cancellationToken)
    {
        var layout = metadata.Layout;
        var shapes = new FormulaShapes();
        var tableStyles = new ExcelTableStyles(sheet, customTableStyles);
        var styles = new ExcelCellStyles(sheet.Workbook.Theme, metadata.Gradients, tableStyles, sheet.Workbook.Style.Font.FontSize,
            new ExcelConditionalFormatting(sheet, metadata.Conditionals), sheet.Workbook.Style.Font.FontName);
        var cells = sheet.CellsUsed(XLCellsUsedOptions.Contents)
            .Select(cell =>
            {
                // Formula analysis dominates a large sheet; a pending cancel stops it within one cell.
                cancellationToken.ThrowIfCancellationRequested();
                return cellReader.Read(cell, sheet.Name, shapes) with { Style = styles.Id(cell) };
            })
            .ToDictionary(cell => cell.Address, StringComparer.OrdinalIgnoreCase);
        var blankCellsOmitted = !AddFilledBlankCells(sheet.CellsUsed(XLCellsUsedOptions.NormalFormats).Concat(tableStyles.Cells()),
            cells, styles, cancellationToken);
        AttachAnnotations(cells, metadata.Annotations);
        // Read after the cells so a cell's look keeps its number; the runs add their looks to the same list.
        var rowStyles = LineStyles(layout.Formats.Rows, line => sheet.Row(line).Style, styles);
        var columnStyles = LineStyles(layout.Formats.Columns, line => sheet.Column(line).Style, styles);
        return new(sheet.Name, [.. cells.Values],
            [.. sheet.MergedRanges.Select(range => range.RangeAddress.ToString()!)],
            IsHidden: sheet.Visibility != XLWorksheetVisibility.Visible, Tables: tables,
            DefaultColumnWidth: layout.Columns.DefaultWidth,
            DefaultColumnWidthIsOpenXml: layout.Columns.DefaultWidthIsOpenXml, ColumnWidths: layout.Columns.Widths,
            CellStyles: styles.Styles, DefaultRowHeight: layout.Rows.DefaultHeight, RowHeights: layout.Rows.Heights,
            RowStyles: rowStyles, ColumnStyles: columnStyles, BlankCellsOmitted: blankCellsOmitted,
            FrozenRows: layout.Frozen.Rows, FrozenColumns: layout.Frozen.Columns);
    }

    /// <summary>The looks of whole rows or columns, in runs; none when no row or column has one.</summary>
    private static StyleRunSnapshot[]? LineStyles(LineFormat[] formats, Func<int, IXLStyle> style, ExcelCellStyles styles)
    {
        var runs = formats
            .Select(format => styles.LineId(style(format.First)) is { } id ? new StyleRunSnapshot(format.First, format.Last, id) : null)
            .OfType<StyleRunSnapshot>()
            .ToArray();
        return runs.Length == 0 ? null : runs;
    }

    /// <summary>
    /// Adds the cells that have a fill or borders but no value, such as input boxes, bands and a table's empty cells, up to
    /// <see cref="WorkbookLimits.MaximumFilledBlankCellsPerSheet"/> so a sheet formatted to its last row stays small.
    /// A whole row or column formatted at once is sent as a run instead (see <see cref="LineStyles"/>).
    /// Returns false when the limit left some out.
    /// </summary>
    private static bool AddFilledBlankCells(IEnumerable<IXLCell> candidates, Dictionary<string, CellSnapshot> cells,
        ExcelCellStyles styles, CancellationToken cancellationToken)
    {
        var added = 0;
        foreach (var cell in candidates)
        {
            if ((added & 1023) == 0)
                cancellationToken.ThrowIfCancellationRequested();
            var address = cell.Address.ToString()!;
            if (cells.ContainsKey(address) || styles.BlankId(cell) is not { } style)
                continue;
            if (++added > WorkbookLimits.MaximumFilledBlankCellsPerSheet)
                return false;
            cells.Add(address, new CellSnapshot(address, null, null, CellValueType.Blank, CellValueState.Blank, "", 0, Style: style));
        }
        return true;
    }

    /// <summary>Puts each note and comment on its cell, adding a blank cell where the cell itself is empty.</summary>
    private static void AttachAnnotations(Dictionary<string, CellSnapshot> cells, IEnumerable<SheetAnnotation> annotations)
    {
        foreach (var group in annotations.ToLookup(a => a.Address, a => a.Content, StringComparer.OrdinalIgnoreCase))
        {
            if (cells.TryGetValue(group.Key, out var existing))
                cells[group.Key] = existing with { Annotations = [.. group] };
            else
                cells.Add(group.Key, new CellSnapshot(group.Key, null, null, CellValueType.Blank, CellValueState.Blank, "", 0, Annotations: [.. group]));
        }
    }

    private static NameSnapshot[] ReadNames(XLWorkbook workbook) =>
        [
            .. workbook.DefinedNames.Select(name => new NameSnapshot(name.Name, null, name.RefersTo)),
            .. workbook.Worksheets.SelectMany(sheet =>
                sheet.DefinedNames.Select(name => new NameSnapshot(name.Name, sheet.Name, name.RefersTo))),
        ];
}
