using System.IO;
using CellTrace.Domain.Workbooks;

namespace CellTrace.Application.Workbooks;

internal interface IWorkbookReader
{
    WorkbookSnapshot Read(string path);
    WorkbookSnapshot Read(Func<Stream> openStream, string fileName);
}
