using CellTrace.Application.Workbooks;
using CellTrace.Domain.Workbooks;

namespace CellTrace.Presentation.WebView;

/// <summary>
/// Runs the formula review for the shown workbook on demand, off the UI thread, and keeps the viewer payload
/// so repeated requests for the same workbook do not scan it again. Call it from the UI thread.
/// </summary>
internal sealed class FormulaReviewCache(ReviewWorkbook review)
{
    private WorkbookSnapshot? source;
    private Task<string>? payload;

    /// <summary>The review as the viewer's JSON, or "null" when it failed or is too large to send.</summary>
    public async Task<string> GetPayloadAsync(WorkbookSnapshot workbook)
    {
        if (payload is null || !ReferenceEquals(source, workbook))
        {
            source = workbook;
            payload = Task.Run(() => WorkbookTransfer.CreateReviewPayload(review.Execute(workbook)));
        }

        var current = payload;
        try
        {
            return await current;
        }
        catch (Exception)
        {
            // Let the next request try again.
            if (ReferenceEquals(payload, current))
                payload = null;
            return "null";
        }
    }
}
