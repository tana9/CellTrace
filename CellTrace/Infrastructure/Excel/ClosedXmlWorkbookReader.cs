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

    // An encrypted workbook and a legacy .xls are both OLE compound files, not the ZIP package .xlsx/.xlsm use.
    private static ReadOnlySpan<byte> CompoundFileSignature => [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1];

    public WorkbookSnapshot Read(Func<Stream> openStream, string fileName, CancellationToken cancellationToken = default)
    {
        // Read the file once so cells and annotations come from the same saved version.
        byte[] content;
        using (var source = openStream())
            content = ReadWithinLimit(source, cancellationToken);

        if (content.AsSpan().StartsWith(CompoundFileSignature))
            throw new WorkbookNotSupportedException(
                "パスワードで保護されたブック、または旧形式（.xls）のファイルは開けません。Excelで保護を解除して .xlsx として保存してから開いてください。");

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
        if (workbook.Worksheets.Sum(sheet => (long)sheet.CellsUsed(XLCellsUsedOptions.Contents).Count())
            > WorkbookLimits.MaximumCellCount)
            throw WorkbookLimits.TooManyCells();

        var names = ReadNames(workbook);
        var tables = workbook.Worksheets.ToDictionary(sheet => sheet.Name, ReadTables, StringComparer.OrdinalIgnoreCase);
        var analyzer = new FormulaReferenceAnalyzer(workbook.Worksheets.Select(sheet => sheet.Name), names,
            tables.SelectMany(entry => (entry.Value ?? []).Select(table => (entry.Key, table))));
        var formatter = new ExcelCellFormatter(CultureInfo.GetCultureInfo("ja-JP"), workbook.Use1904DateSystem);
        using var annotationInput = new MemoryStream(content, writable: false);
        var annotations = WorkbookAnnotations.Read(annotationInput);
        var sheets = workbook.Worksheets.Select(sheet =>
            ReadSheet(sheet, analyzer, formatter, annotations[sheet.Name], tables[sheet.Name], cancellationToken)).ToArray();
        return new WorkbookSnapshot(fileName, sheets, names);
    }

    // The whole file is held in memory, so refuse oversized input before and while copying it.
    private static byte[] ReadWithinLimit(Stream source, CancellationToken cancellationToken)
    {
        if (source.CanSeek && source.Length > WorkbookLimits.MaximumFileBytes)
            throw WorkbookLimits.FileTooLarge();

        using var buffer = new MemoryStream();
        var chunk = new byte[81_920];
        int read;
        while ((read = source.Read(chunk)) > 0)
        {
            cancellationToken.ThrowIfCancellationRequested();
            if (buffer.Length + read > WorkbookLimits.MaximumFileBytes)
                throw WorkbookLimits.FileTooLarge();
            buffer.Write(chunk, 0, read);
        }
        return buffer.ToArray();
    }

    private static SheetSnapshot ReadSheet(IXLWorksheet sheet, FormulaReferenceAnalyzer analyzer,
        ExcelCellFormatter formatter, IEnumerable<SheetAnnotation> annotations, TableSnapshot[]? tables,
        CancellationToken cancellationToken)
    {
        var byAddress = annotations.ToLookup(a => a.Address, a => a.Content, StringComparer.OrdinalIgnoreCase);
        var cells = sheet.CellsUsed(XLCellsUsedOptions.Contents)
            .Select(cell =>
            {
                // Formula analysis dominates a large sheet; a pending cancel stops it within one cell.
                cancellationToken.ThrowIfCancellationRequested();
                return ReadCell(cell, sheet.Name, analyzer, formatter);
            })
            .ToDictionary(cell => cell.Address, StringComparer.OrdinalIgnoreCase);
        foreach (var group in byAddress)
        {
            if (cells.TryGetValue(group.Key, out var existing))
                cells[group.Key] = existing with { Annotations = group.ToArray() };
            else
                cells.Add(group.Key, new CellSnapshot(group.Key, null, null, CellValueType.Blank, CellValueState.Blank, "", 0, Annotations: group.ToArray()));
        }
        return new(sheet.Name, cells.Values.ToArray(),
            sheet.MergedRanges.Select(range => range.RangeAddress.ToString()!).ToArray(),
            IsHidden: sheet.Visibility != XLWorksheetVisibility.Visible, Tables: tables);
    }

    private static TableSnapshot[]? ReadTables(IXLWorksheet sheet)
    {
        var tables = new List<TableSnapshot>();
        foreach (var table in sheet.Tables)
        {
            var address = table.RangeAddress;
            var first = address.FirstAddress.RowNumber + (table.ShowHeaderRow ? 1 : 0);
            var last = address.LastAddress.RowNumber - (table.ShowTotalsRow ? 1 : 0);
            var columns = table.Fields.Select((field, offset) =>
            {
                var column = address.FirstAddress.ColumnNumber + offset;
                var range = last >= first ? sheet.Range(first, column, last, column).RangeAddress.ToString() : null;
                return new TableColumnSnapshot(field.Name, range);
            }).ToArray();
            if (columns.Length > 0)
                tables.Add(new TableSnapshot(table.Name, columns, address.FirstAddress.RowNumber,
                    address.LastAddress.RowNumber, address.FirstAddress.ColumnNumber, table.ShowHeaderRow, table.ShowTotalsRow));
        }
        return tables.Count == 0 ? null : [.. tables];
    }

    private static NameSnapshot[] ReadNames(XLWorkbook workbook) =>
        workbook.DefinedNames.Select(name => new NameSnapshot(name.Name, null, name.RefersTo))
            .Concat(workbook.Worksheets.SelectMany(sheet =>
                sheet.DefinedNames.Select(name => new NameSnapshot(name.Name, sheet.Name, name.RefersTo))))
            .ToArray();

    private static CellValueType ValueTypeOf(XLDataType type) => type switch
    {
        XLDataType.Blank => CellValueType.Blank,
        XLDataType.Boolean => CellValueType.Boolean,
        XLDataType.Number => CellValueType.Number,
        XLDataType.Text => CellValueType.Text,
        XLDataType.Error => CellValueType.Error,
        XLDataType.DateTime => CellValueType.DateTime,
        XLDataType.TimeSpan => CellValueType.TimeSpan,
        _ => throw new ArgumentOutOfRangeException(nameof(type), type, null)
    };

    private static CellSnapshot ReadCell(IXLCell cell, string sheet, FormulaReferenceAnalyzer analyzer, ExcelCellFormatter formatter)
    {
        var formula = cell.HasFormula ? "=" + cell.FormulaA1 : null;
        // Never use Value for a formula; it can evaluate instead of returning the saved cache.
        var value = formula is null ? cell.Value : cell.CachedValue;
        var state = formula is null ? CellValueState.Input : value.IsBlank ? CellValueState.MissingCache : CellValueState.Cached;
        var style = cell.Style.NumberFormat;
        var raw = value.IsBlank ? null : value.ToString(CultureInfo.InvariantCulture);
        var formatted = formatter.Format(value, style.Format, style.NumberFormatId);
        var address = cell.Address.ToString()!;
        return new CellSnapshot(address, formula,
            raw,
            ValueTypeOf(value.Type), state, style.Format, style.NumberFormatId,
            formatted == raw ? null : formatted,
            formula is null ? null : analyzer.Analyze(formula, sheet, address));
    }
}
