using CellTrace.Domain.Workbooks;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellTrace.Infrastructure.Excel;

/// <summary>
/// Another workbook a formula refers to: its file name and the values Excel kept for its cells when this workbook
/// was saved, by sheet and address. The other file itself is never opened.
/// </summary>
internal sealed record ExternalWorkbookLink(
    string FileName, IReadOnlyDictionary<string, IReadOnlyDictionary<string, string>> Values)
{
    public string? Value(string sheet, string address) =>
        Values.GetValueOrDefault(sheet)?.GetValueOrDefault(address);
}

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
            links[i + 1] = new(FileName(path) ?? $"[{i + 1}]", CachedValues(book));
        }
        return links;
    }

    private static Dictionary<string, IReadOnlyDictionary<string, string>> CachedValues(ExternalBook book)
    {
        var sheetNames = book.SheetNames?.Elements<SheetName>().Select(s => s.Val?.Value ?? "").ToArray() ?? [];
        var values = new Dictionary<string, IReadOnlyDictionary<string, string>>(SheetNameComparison.Comparer);
        foreach (var data in book.SheetDataSet?.Elements<ExternalSheetData>() ?? [])
        {
            if (data.SheetId?.Value is not { } sheetId || sheetId >= sheetNames.Length)
                continue;
            var cells = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (var cell in data.Elements<ExternalRow>().SelectMany(row => row.Elements<ExternalCell>()))
            {
                if (cell.CellReference?.Value is { } address && cell.Xstring?.Text is { } value)
                    cells[address] = value;
            }
            values[sheetNames[sheetId]] = cells;
        }
        return values;
    }

    /// <summary>The file name at the end of a link's path, such as 売上.xlsx from file:///C:/共有/売上.xlsx.</summary>
    private static string? FileName(string? path)
    {
        if (string.IsNullOrWhiteSpace(path))
            return null;
        var text = Uri.UnescapeDataString(path);
        var name = text[(text.LastIndexOfAny(['/', '\\']) + 1)..];
        return name.Length > 0 ? name : text;
    }
}
