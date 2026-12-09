using System.IO;
using CellTrace.Domain.Workbooks;

namespace CellTrace.Application.Workbooks;

internal sealed class OpenWorkbook(IWorkbookReader reader)
{
    public Task<WorkbookSnapshot> ExecuteAsync(string path, CancellationToken cancellationToken = default) =>
        Task.Run(() => ReadWorkbook(path), cancellationToken);

    public Task<WorkbookSnapshot> ExecuteAsync(Func<Stream> openStream, string fileName, CancellationToken cancellationToken = default) =>
        Task.Run(() =>
        {
            ValidateName(fileName);
            return ValidateWorkbook(reader.Read(openStream, Path.GetFileName(fileName)));
        }, cancellationToken);

    private WorkbookSnapshot ReadWorkbook(string path)
    {
        ValidateName(path);
        return ValidateWorkbook(reader.Read(path));
    }

    private static void ValidateName(string path)
    {
        ArgumentException.ThrowIfNullOrWhiteSpace(path);

        if (!string.Equals(Path.GetExtension(path), ".xlsx", StringComparison.OrdinalIgnoreCase))
        {
            throw new NotSupportedException("対応形式は .xlsx のみです。");
        }

    }

    private static WorkbookSnapshot ValidateWorkbook(WorkbookSnapshot workbook)
    {
        if (workbook.Sheets.Length == 0)
        {
            throw new InvalidOperationException("表示できるシートがありません。");
        }

        if (workbook.Sheets.Sum(sheet => (long)sheet.Cells.Length) > WorkbookLimits.MaximumCellCount)
        {
            throw WorkbookLimits.TooManyCells();
        }

        return workbook;
    }
}
