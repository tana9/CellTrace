using System.IO;
using CellTrace.Application.Workbooks;

namespace CellTrace.Infrastructure.Desktop;

/// <summary>Reads the sample workbook embedded in the app (CellTrace/samples, see CellTrace.csproj).</summary>
internal sealed class EmbeddedSampleWorkbook : ISampleWorkbook
{
    public string FileName => "SalesSample.xlsx";

    public Stream Open() =>
        typeof(EmbeddedSampleWorkbook).Assembly.GetManifestResourceStream("CellTrace.Samples." + FileName)
        ?? throw new FileNotFoundException("同梱サンプルが見つかりません。");
}
