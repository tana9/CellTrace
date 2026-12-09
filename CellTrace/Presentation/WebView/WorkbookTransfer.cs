using System.Text;
using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Text.Unicode;
using CellTrace.Domain.Workbooks;

namespace CellTrace.Presentation.WebView;

internal static class WorkbookTransfer
{
    internal const int CellChunkLength = 2_000_000;
    private const int CellsPerChunk = 4_000;
    private const int HeaderLength = 16_000_000;

    private static readonly JsonSerializerOptions Options = new(JsonSerializerDefaults.Web)
    {
        // Workbook strings are inserted as JSON literals in trusted viewer calls.
        // Keep non-ASCII text as is (\uXXXX would grow Japanese text sixfold); HTML-sensitive and quote characters stay escaped.
        Encoder = JavaScriptEncoder.Create(UnicodeRanges.All),
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull
    };

    internal static string CreateHeader(WorkbookSnapshot source)
    {
        var header = source with { Sheets = source.Sheets.Select(sheet => sheet with { Cells = [] }).ToArray() };
        var cellCounts = source.Sheets.Select(sheet => sheet.Cells.Length).ToArray();
        var json = JsonSerializer.Serialize(new { workbook = header, cellCounts }, Options);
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
            var cell = JsonSerializer.Serialize(cells[i], Options);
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
