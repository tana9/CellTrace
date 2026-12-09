using System.Text.Json;
using CellTrace.Application.Viewer;
using CellTrace.Application.Workbooks;
using CellTrace.Domain.Workbooks;

namespace CellTrace.Presentation.WebView;

/// <summary>
/// Runs the formula review for the shown workbook on demand, off the UI thread, and keeps the viewer payload
/// so repeated requests for the same workbook do not scan it again. Call it from the UI thread.
/// </summary>
internal sealed class FormulaReviewCache(ReviewWorkbook review)
{
    private const int MaximumPayloadLength = 16_000_000;

    private WorkbookSnapshot? _source;
    private Task<string>? _payload;

    /// <summary>The review as the viewer's JSON, or "null" when it failed or is too large to send.</summary>
    public async Task<string> GetPayloadAsync(WorkbookSnapshot workbook)
    {
        if (_payload is null || !ReferenceEquals(_source, workbook))
        {
            _source = workbook;
            _payload = Task.Run(() => CreatePayload(review.Execute(workbook)));
        }

        var current = _payload;
        try
        {
            return await current;
        }
        catch (Exception)
        {
            // Let the next request try again.
            if (ReferenceEquals(_payload, current))
                _payload = null;
            return "null";
        }
    }

    /// <summary>The reviewed sheets' findings as the viewer's JSON, or "null" when it is too large to send.</summary>
    internal static string CreatePayload(WorkbookSnapshot reviewed)
    {
        var sheets = reviewed.Sheets
            .Where(sheet => sheet.ReviewFindings is { Length: > 0 })
            .Select(sheet => new FormulaReviewResponse(sheet.Name, sheet.ReviewFindings!));
        var json = JsonSerializer.Serialize(sheets, WorkbookWireJson.Options);
        return json.Length <= MaximumPayloadLength ? json : "null";
    }
}
