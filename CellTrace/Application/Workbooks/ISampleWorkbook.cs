using System.IO;

namespace CellTrace.Application.Workbooks;

/// <summary>The sample workbook that ships with the app, for trying it without a file of one's own.</summary>
internal interface ISampleWorkbook
{
    string FileName { get; }

    Stream Open();
}
