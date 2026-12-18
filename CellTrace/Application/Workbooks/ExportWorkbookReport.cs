using System.IO;
using CellTrace.Domain.Workbooks;

namespace CellTrace.Application.Workbooks;

/// <summary>
/// Saves the workbook as the app shows it: every sheet, hidden ones too, with its notes and comments, tables, names,
/// other workbooks' saved values and the formula review's findings. The report has no options, so what a reader sees
/// is what the app showed.
/// </summary>
internal sealed class ExportWorkbookReport(IWorkbookReportWriter writer, ReviewWorkbook review)
{
    public Task ExecuteAsync(string path, WorkbookSnapshot workbook) =>
        Task.Run(() =>
        {
            ArgumentException.ThrowIfNullOrWhiteSpace(path);
            if (!string.Equals(Path.GetExtension(path), ".html", StringComparison.OrdinalIgnoreCase))
                throw new NotSupportedException("保存形式は .html のみです。");

            // The findings are the ones the app's own review shows when it is turned on; the report starts with
            // the review off, as the app does, and turns it on without asking anyone.
            writer.Write(path, review.Execute(workbook));
        });
}
