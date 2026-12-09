using System.Text;
using System.Text.Json;
using CellTrace.Application.Workbooks;
using CellTrace.Domain.Workbooks;

namespace CellTrace.Presentation.WebView;

internal static class WorkbookTransfer
{
    internal const int CellChunkLength = 2_000_000;
    private const int CellsPerChunk = 4_000;
    private const int HeaderLength = 16_000_000;

    private const int MaximumReviewPayloadLength = 16_000_000;

    internal static string CreateReviewPayload(WorkbookSnapshot source)
    {
        var sheets = source.Sheets
            .Where(sheet => sheet.ReviewFindings is { Length: > 0 })
            .Select(sheet => new FormulaReviewResponse(sheet.Name, sheet.ReviewFindings!));
        var json = JsonSerializer.Serialize(sheets, WorkbookWireJson.Options);
        return json.Length <= MaximumReviewPayloadLength ? json : "null";
    }

    internal static string CreateHeader(WorkbookSnapshot source)
    {
        var header = source with { Sheets = source.Sheets.Select(sheet => sheet with { Cells = [] }).ToArray() };
        var cellCounts = source.Sheets.Select(sheet => sheet.Cells.Length).ToArray();
        var json = JsonSerializer.Serialize(new WorkbookTransferHeader(header, cellCounts), WorkbookWireJson.Options);
        return json.Length <= HeaderLength
            ? json
            : throw new NotSupportedException("シート構成のデータが大きすぎます。");
    }

    internal static (string Json, int Count) CreateChunk(CellSnapshot[] cells, int offset)
    {
        ArgumentOutOfRangeException.ThrowIfNegative(offset);
        ArgumentOutOfRangeException.ThrowIfGreaterThanOrEqual(offset, cells.Length);
        var end = offset + Math.Min(CellsPerChunk, cells.Length - offset);
        var chunk = new StringBuilder("[");
        var count = 0;
        for (var i = offset; i < end; i++)
        {
            var cell = JsonSerializer.Serialize(cells[i], WorkbookWireJson.Options);
            var comma = count > 0 ? 1 : 0;
            if (cell.Length > CellChunkLength - chunk.Length - comma - 1)
            {
                if (count == 0)
                    throw new NotSupportedException("1つのセルのデータが大きすぎます。");

                break;
            }

            if (comma != 0)
                chunk.Append(',');
            chunk.Append(cell);
            count++;
        }

        return (chunk.Append(']').ToString(), count);
    }
}
