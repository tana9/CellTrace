using System.IO;
using CellTrace.Application.Workbooks;
using CellTrace.Domain.Workbooks;

namespace CellTrace.Infrastructure.Reports;

internal sealed class HtmlWorkbookReportWriter : IWorkbookReportWriter
{
    public void Write(string path, WorkbookSnapshot workbook, WorkbookReportOptions options)
    {
        var destination = Path.GetFullPath(path);
        var temp = Path.Combine(Path.GetDirectoryName(destination)!, $".celltrace-{Guid.NewGuid():N}.tmp");
        try
        {
            using (var stream = new FileStream(temp, FileMode.CreateNew, FileAccess.Write, FileShare.None))
            {
                InteractiveWorkbookReport.Render(stream, workbook, options.IncludeReview, options.StartCell);
            }

            File.Move(temp, destination, overwrite: true);
        }
        finally
        {
            if (File.Exists(temp))
                File.Delete(temp);
        }
    }
}
