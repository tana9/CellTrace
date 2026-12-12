using CellTrace.Domain.Workbooks;

namespace CellTrace.Application.Workbooks;

/// <summary>Which of a workbook's sheets a report holds, and what they hold: one rule for the dialog and the export.</summary>
internal static class ReportSheets
{
    /// <summary>The sheets the options choose, in the workbook's order.</summary>
    /// <exception cref="ArgumentException">A chosen sheet is not in the workbook.</exception>
    public static SheetSnapshot[] Select(WorkbookSnapshot workbook, WorkbookReportOptions options) =>
        options.Scope switch
        {
            WorkbookReportScope.AllSheets => workbook.Sheets,
            WorkbookReportScope.VisibleSheets => [.. workbook.Sheets.Where(sheet => !sheet.IsHidden)],
            WorkbookReportScope.SelectedSheets => SelectNamed(workbook, options.SheetNames ?? []),
            _ => throw new ArgumentOutOfRangeException(nameof(options))
        };

    private static SheetSnapshot[] SelectNamed(WorkbookSnapshot workbook, string[] sheetNames)
    {
        var wanted = sheetNames.ToHashSet(SheetNameComparison.Comparer);
        var selected = workbook.Sheets.Where(sheet => wanted.Contains(sheet.Name)).ToArray();
        if (selected.Length != wanted.Count)
            throw new ArgumentException("ブックにないシートが指定されています。", nameof(sheetNames));

        return selected;
    }
}

/// <summary>
/// What a report would hold, to check before it is shared: its cells with a value or a formula, its formulas, and the
/// formulas that name a sheet left out. Those keep the sheet's name and figures in their text and saved values.
/// </summary>
internal sealed record ReportContents(int Cells, int Formulas, int OutsideFormulas, string[] OutsideSheets)
{
    public static ReportContents Of(IReadOnlyCollection<SheetSnapshot> sheets)
    {
        var included = sheets.Select(sheet => sheet.Name).ToHashSet(SheetNameComparison.Comparer);
        int cells = 0, formulas = 0, outsideFormulas = 0;
        var outsideSheets = new List<string>();
        var seen = new HashSet<string>(SheetNameComparison.Comparer);
        foreach (var cell in sheets.SelectMany(sheet => sheet.Cells))
        {
            if (cell.Formula is null && cell.Value is null)
                continue;
            cells++;
            if (cell.Formula is null)
                continue;
            formulas++;
            var outside = (cell.Analysis?.Refs ?? [])
                .Select(reference => reference.Sheet)
                .OfType<string>()
                .Where(name => !included.Contains(name))
                .ToArray();
            if (outside.Length == 0)
                continue;
            outsideFormulas++;
            outsideSheets.AddRange(outside.Where(seen.Add));
        }
        return new(cells, formulas, outsideFormulas, [.. outsideSheets]);
    }
}
