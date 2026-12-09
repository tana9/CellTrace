using CellTrace.Domain.Workbooks;

namespace CellTrace.Application.Workbooks;

internal interface IWorkbookReportWriter
{
    void Write(string path, WorkbookSnapshot workbook, WorkbookReportOptions options);
}
