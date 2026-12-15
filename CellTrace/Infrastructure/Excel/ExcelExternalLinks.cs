using CellTrace.Application.Workbooks;
using CellTrace.Domain.Workbooks;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellTrace.Infrastructure.Excel;

/// <summary>
/// Another workbook a formula refers to: its file name, its folder and the values Excel kept for its cells when this
/// workbook was saved, by sheet and address. The other file itself is never opened.
/// </summary>
internal sealed record ExternalWorkbookLink(
    string FileName, string? Folder, IReadOnlyDictionary<string, IReadOnlyDictionary<string, ExternalCellValue>> Values)
{
    public ExternalCellValue? Value(string sheet, string address) =>
        Values.GetValueOrDefault(sheet)?.GetValueOrDefault(address);
}

internal sealed record ExternalCellValue(string Text, CellValueType Type);

/// <summary>Reads the workbook's links to other workbooks, numbered as formulas name them: [1]Sheet!A1.</summary>
internal static class ExcelExternalLinks
{
    public static IReadOnlyDictionary<int, ExternalWorkbookLink> Read(WorkbookPart workbook)
    {
        var links = new Dictionary<int, ExternalWorkbookLink>();
        var references = workbook.Workbook?.ExternalReferences?.Elements<ExternalReference>().ToArray() ?? [];
        for (var i = 0; i < references.Length; i++)
        {
            if (references[i].Id?.Value is not { } id || !workbook.TryGetPartById(id, out var part)
                || part is not ExternalWorkbookPart external
                || external.ExternalLink?.GetFirstChild<ExternalBook>() is not { } book)
                continue;
            var path = book.Id?.Value is { } pathId
                ? external.ExternalRelationships.FirstOrDefault(r => r.Id == pathId)?.Uri.OriginalString
                : null;
            var (folder, name) = SplitPath(path);
            links[i + 1] = new(name ?? $"[{i + 1}]", folder, CachedValues(book));
        }
        return links;
    }

    /// <summary>
    /// The linked workbooks as the viewer receives them, with the values kept for the ranges the sheets' formulas refer
    /// to (a single cell's value goes with its reference), up to the limits on their number and length.
    /// </summary>
    public static ExternalBookSnapshot[]? Snapshots(IReadOnlyDictionary<int, ExternalWorkbookLink>? links,
        IEnumerable<SheetSnapshot> sheets)
    {
        if (links is not { Count: > 0 })
            return null;
        var ranges = sheets.SelectMany(sheet => sheet.Cells)
            .SelectMany(cell => cell.Analysis?.Externals ?? [])
            .Where(x => x.R1 != x.R2 || x.C1 != x.C2)
            .ToLookup(x => x.Number);
        var budget = new Budget();
        return [.. links.OrderBy(link => link.Key).Select(link => new ExternalBookSnapshot(
            link.Key, link.Value.FileName, link.Value.Folder,
            [.. ranges[link.Key].GroupBy(x => x.Sheet, SheetNameComparison.Comparer)
                .Select(group => RangeValues(group.Key, group, link.Value, budget))
                .OfType<ExternalSheetSnapshot>()]))];
    }

    private static ExternalSheetSnapshot? RangeValues(string sheet, IEnumerable<ExternalCellReference> references,
        ExternalWorkbookLink link, Budget budget)
    {
        if (link.Values.GetValueOrDefault(sheet) is not { } values)
            return null;
        // Formulas copied down a column each refer to a range of their own, but to few different sets of columns.
        var areas = references.GroupBy(x => (x.C1, x.C2))
            .Select(group => (Columns: group.Key, Rows: new RowSpans(group.Select(x => (x.R1, x.R2)))))
            .ToArray();
        var cells = new List<CellSnapshot>();
        foreach (var (address, value) in values)
        {
            if (!CellPoint.TryParse(address, out var point)
                || !areas.Any(a => a.Columns.C1 <= point.Column && point.Column <= a.Columns.C2 && a.Rows.Contains(point.Row)))
                continue;
            if (!budget.Take(value.Text.Length))
                return new(sheet, [.. cells], CellsOmitted: true);
            cells.Add(new(point.ToA1(), null, value.Text, value.Type, CellValueState.Cached, "", 0));
        }
        return new(sheet, [.. cells]);
    }

    /// <summary>The rows some ranges cover together, as spans in order that do not touch, to be searched quickly.</summary>
    private sealed class RowSpans
    {
        private readonly List<int> _first = [];
        private readonly List<int> _last = [];

        public RowSpans(IEnumerable<(int First, int Last)> spans)
        {
            foreach (var (first, last) in spans.Order())
            {
                if (_last.Count > 0 && first <= _last[^1] + 1)
                    _last[^1] = Math.Max(_last[^1], last);
                else
                {
                    _first.Add(first);
                    _last.Add(last);
                }
            }
        }

        public bool Contains(int row)
        {
            var i = _first.BinarySearch(row);
            // Not a first row: the span before where it would go is the only one that can hold it.
            return i >= 0 || ~i > 0 && row <= _last[~i - 1];
        }
    }

    /// <summary>What is left of <see cref="WorkbookLimits.MaximumExternalCells"/> and the length limit.</summary>
    private sealed class Budget
    {
        private int _cells = WorkbookLimits.MaximumExternalCells;
        private int _length = WorkbookLimits.MaximumExternalTextLength;

        public bool Take(int length)
        {
            if (_cells == 0 || length > _length)
                return false;
            _cells--;
            _length -= length;
            return true;
        }
    }

    private static Dictionary<string, IReadOnlyDictionary<string, ExternalCellValue>> CachedValues(ExternalBook book)
    {
        var sheetNames = book.SheetNames?.Elements<SheetName>().Select(s => s.Val?.Value ?? "").ToArray() ?? [];
        var values = new Dictionary<string, IReadOnlyDictionary<string, ExternalCellValue>>(SheetNameComparison.Comparer);
        foreach (var data in book.SheetDataSet?.Elements<ExternalSheetData>() ?? [])
        {
            if (data.SheetId?.Value is not { } sheetId || sheetId >= sheetNames.Length)
                continue;
            var cells = new Dictionary<string, ExternalCellValue>(StringComparer.OrdinalIgnoreCase);
            foreach (var cell in data.Elements<ExternalRow>().SelectMany(row => row.Elements<ExternalCell>()))
            {
                if (cell.CellReference?.Value is { } address && cell.Xstring?.Text is { } value)
                    cells[address] = CachedValue(cell.DataType?.Value, value);
            }
            values[sheetNames[sheetId]] = cells;
        }
        return values;
    }

    private static ExternalCellValue CachedValue(CellValues? type, string value)
    {
        if (type == CellValues.Boolean)
            return new(value is "1" or "true" ? "TRUE" : "FALSE", CellValueType.Boolean);
        if (type == CellValues.Error)
            return new(value, CellValueType.Error);
        return new(value, type is null || type == CellValues.Number ? CellValueType.Number : CellValueType.Text);
    }

    /// <summary>
    /// A link's path as its folder and file name: C:\共有 and 売上.xlsx from file:///C:/共有/売上.xlsx. A link to a file
    /// in this workbook's own folder has only the name.
    /// </summary>
    private static (string? Folder, string? Name) SplitPath(string? path)
    {
        if (string.IsNullOrWhiteSpace(path))
            return (null, null);
        var text = Uri.UnescapeDataString(path);
        if (text.StartsWith("file:", StringComparison.OrdinalIgnoreCase))
        {
            // file:///C:/x and file:///\\server\x hold a whole path; file://server/x names the server first.
            var rest = text["file:".Length..];
            text = (rest.StartsWith("///", StringComparison.Ordinal) ? rest[3..] : rest).Replace('/', '\\');
        }
        var end = text.LastIndexOfAny(['/', '\\']);
        var name = text[(end + 1)..];
        return (end > 0 ? text[..end] : null, name.Length > 0 ? name : null);
    }
}
