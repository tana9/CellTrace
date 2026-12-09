using System.IO;
using CellTrace.Domain.Workbooks;

namespace CellTrace.Application.Workbooks;

internal sealed class ExportWorkbookReport(IWorkbookReportWriter writer, ReviewWorkbook review)
{
    public Task ExecuteAsync(string path, WorkbookSnapshot workbook, WorkbookReportOptions? options = null) =>
        Task.Run(() =>
        {
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            if (!string.Equals(Path.GetExtension(path), ".html", StringComparison.OrdinalIgnoreCase))
                throw new NotSupportedException("保存形式は .html のみです。");

            var settings = options ?? new WorkbookReportOptions();
            var sheets = SelectSheets(workbook, settings);
            if (sheets.Length == 0)
                throw new ArgumentException("出力するシートを1つ以上選んでください。");

            var report = workbook with
            {
                Sheets = sheets.Select(sheet => sheet with { ReviewFindings = null }).ToArray(),
                Names = []
            };
            writer.Write(path, settings.IncludeReview ? review.Execute(report) : report, settings);
        });

    private static SheetSnapshot[] SelectSheets(WorkbookSnapshot workbook, WorkbookReportOptions options) =>
        options.Scope switch
        {
            WorkbookReportScope.AllSheets => workbook.Sheets,
            WorkbookReportScope.VisibleSheets => workbook.Sheets.Where(sheet => !sheet.IsHidden).ToArray(),
            WorkbookReportScope.SelectedSheets => SelectNamedSheets(workbook, options.SheetNames ?? []),
            _ => throw new ArgumentOutOfRangeException(nameof(options))
        };

    private static SheetSnapshot[] SelectNamedSheets(WorkbookSnapshot workbook, string[] sheetNames)
    {
        var wanted = sheetNames.ToHashSet(StringComparer.OrdinalIgnoreCase);
        var selected = workbook.Sheets.Where(sheet => wanted.Contains(sheet.Name)).ToArray();
        if (selected.Length != wanted.Count)
            throw new ArgumentException("ブックにないシートが指定されています。", nameof(sheetNames));

        return selected;
    }
}
