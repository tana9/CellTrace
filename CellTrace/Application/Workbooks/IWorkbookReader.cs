using System.IO;
using CellTrace.Domain.Workbooks;

namespace CellTrace.Application.Workbooks;

internal interface IWorkbookReader
{
    WorkbookSnapshot Read(string path, CancellationToken cancellationToken = default);
    WorkbookSnapshot Read(Func<Stream> openStream, string fileName, CancellationToken cancellationToken = default);
}
