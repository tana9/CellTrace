using CellTrace.Domain.Workbooks;

namespace CellTrace.Presentation.WebView;

/// <summary>
/// Answers the page's request for the formula review of the workbook it shows. The page may show an incoming workbook
/// before the app has recorded it, so a request made while a workbook is being sent waits until the transfer settles.
/// An answer for a workbook that has since been replaced is dropped.
/// </summary>
/// <param name="send">Sends the review to the page, with the revision of the workbook it is for.</param>
internal sealed class FormulaReviewResponder(FormulaReviewCache reviews, Func<int, string, Task> send)
{
    private WorkbookSnapshot? _workbook;
    private int _revision;
    private bool _transferring;
    private bool _deferred;

    /// <summary>A workbook is being sent: requests wait for it to settle.</summary>
    public void BeginTransfer() => _transferring = true;

    /// <summary>
    /// The transfer settled with the page showing this workbook and revision. Returns the answer to a request that waited,
    /// if one did.
    /// </summary>
    public Task EndTransfer(WorkbookSnapshot? shown, int revision)
    {
        _transferring = false;
        _workbook = shown;
        _revision = revision;
        if (!_deferred)
            return Task.CompletedTask;
        _deferred = false;
        return AnswerAsync();
    }

    public async Task AnswerAsync()
    {
        if (_transferring)
        {
            _deferred = true;
            return;
        }
        if (_workbook is not { } source)
            return;

        var requested = _revision;
        var payload = await reviews.GetPayloadAsync(source);
        if (requested == _revision && ReferenceEquals(_workbook, source))
            await send(requested, payload);
    }
}
