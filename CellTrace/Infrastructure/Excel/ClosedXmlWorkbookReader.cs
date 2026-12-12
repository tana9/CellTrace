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
        using var input = new MemoryStream(content, writable: false);
        using var workbook = new XLWorkbook(input);
        cancellationToken.ThrowIfCancellationRequested();
        // Stop before formula analysis and formatting, the costly part of a huge workbook.
        EnsureWithinCellLimit(workbook);

        var names = ReadNames(workbook);
        var tables = workbook.Worksheets.ToDictionary(sheet => sheet.Name, WorksheetTables.Read, SheetNameComparison.Comparer);
        var analyzer = new FormulaReferenceAnalyzer(workbook.Worksheets.Select(sheet => sheet.Name), names,
            tables.SelectMany(entry => (entry.Value ?? []).Select(table => (entry.Key, table))));
        var cellReader = new ExcelCellReader(analyzer,
            new ExcelCellFormatter(CultureInfo.GetCultureInfo("ja-JP"), workbook.Use1904DateSystem));
        using var annotationInput = new MemoryStream(content, writable: false);
        var metadata = WorkbookPackageMetadataReader.Read(annotationInput, cancellationToken);
        var sheets = workbook.Worksheets.Select(sheet =>
            ReadSheet(sheet, cellReader, metadata.Annotations[sheet.Name], tables[sheet.Name],
                metadata.Layouts.GetValueOrDefault(sheet.Name) ?? SheetLayout.Default,
                metadata.Gradients.GetValueOrDefault(sheet.Name),
                cancellationToken)).ToArray();
        return new WorkbookSnapshot(fileName, sheets, names, metadata.DefaultFontName, metadata.DefaultFontSize);
    }

    private static void EnsureWithinCellLimit(XLWorkbook workbook)
    {
        if (workbook.Worksheets.Sum(sheet => (long)sheet.CellsUsed(XLCellsUsedOptions.Contents).Count())
            > WorkbookLimits.MaximumCellCount)
            throw WorkbookLimits.TooManyCells();
    }

    private static SheetSnapshot ReadSheet(IXLWorksheet sheet, ExcelCellReader cellReader,
        IEnumerable<SheetAnnotation> annotations, TableSnapshot[]? tables, SheetLayout layout,
        IReadOnlyDictionary<string, GradientStopColor[]>? gradients,
        CancellationToken cancellationToken)
    {
        var shapes = new FormulaShapes();
        var styles = new ExcelCellStyles(sheet.Workbook.Theme, gradients);
        var cells = sheet.CellsUsed(XLCellsUsedOptions.Contents)
            .Select(cell =>
            {
                // Formula analysis dominates a large sheet; a pending cancel stops it within one cell.
                cancellationToken.ThrowIfCancellationRequested();
                return cellReader.Read(cell, sheet.Name, shapes) with { Style = styles.Id(cell) };
            })
            .ToDictionary(cell => cell.Address, StringComparer.OrdinalIgnoreCase);
        AttachAnnotations(cells, annotations);
        return new(sheet.Name, [.. cells.Values],
            [.. sheet.MergedRanges.Select(range => range.RangeAddress.ToString()!)],
            IsHidden: sheet.Visibility != XLWorksheetVisibility.Visible, Tables: tables,
            DefaultColumnWidth: layout.Columns.DefaultWidth,
            DefaultColumnWidthIsOpenXml: layout.Columns.DefaultWidthIsOpenXml, ColumnWidths: layout.Columns.Widths,
            CellStyles: styles.Styles, DefaultRowHeight: layout.Rows.DefaultHeight, RowHeights: layout.Rows.Heights);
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
