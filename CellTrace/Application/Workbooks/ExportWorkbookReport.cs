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
            var sheets = ReportSheets.Select(workbook, settings);
            if (sheets.Length == 0)
                throw new ArgumentException("出力するシートを1つ以上選んでください。");

            var selected = workbook with
            {
                Sheets = [.. sheets.Select(sheet => sheet with { ReviewFindings = null })],
                Names = []
            };
            // A start cell on a sheet left out of the report has nothing to open on.
            if (settings.StartCell is { } start && !sheets.Any(sheet => SheetNameComparison.Comparer.Equals(sheet.Name, start.Sheet)))
                settings = settings with { StartCell = null };
            writer.Write(path, ReportContent(settings.IncludeReview ? review.Execute(selected) : selected), settings);
        });

    /// <summary>
    /// What the report carries: cells with a formula or a value and their analysis. Notes, comments and tables stay
    /// out, and so does the folder the workbook was read from. Other workbooks' folders and the tables of values kept
    /// from them stay out too: a lookup can bring in far more of another file than the formulas show.
    /// </summary>
    private static WorkbookSnapshot ReportContent(WorkbookSnapshot workbook) => workbook with
    {
        FileName = Path.GetFileName(workbook.FileName),
        ExternalBooks = null,
        Sheets = [.. workbook.Sheets.Select(sheet => sheet with
        {
            Tables = null,
            Cells = [.. sheet.Cells
                .Where(cell => cell.Formula is not null || cell.Value is not null)
                .Select(cell => cell with { Annotations = null })]
        })]
    };
}
