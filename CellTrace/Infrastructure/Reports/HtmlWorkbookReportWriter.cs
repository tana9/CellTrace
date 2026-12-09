using System.IO;
using System.Text;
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
            using (var writer = new StreamWriter(stream, new UTF8Encoding(false)))
            {
                switch (options.Format)
                {
                    case WorkbookReportFormat.Static:
                        new HtmlWorkbookReport(writer, workbook).Render();
                        break;
                    case WorkbookReportFormat.Interactive:
                        InteractiveWorkbookReport.Render(writer, workbook, options.IncludeReview);
                        break;
                    default:
                        throw new ArgumentOutOfRangeException(nameof(options));
                }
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
