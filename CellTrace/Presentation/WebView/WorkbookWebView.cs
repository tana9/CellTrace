using System.Text.Json;
using CellTrace.Application.Viewer;
using CellTrace.Application.Workbooks;
using CellTrace.Domain.Workbooks;
using CellTrace.Presentation.ViewModels;
using Microsoft.Web.WebView2.Wpf;

namespace CellTrace.Presentation.WebView;

/// <summary>Shows workbooks in the viewer page: sends them in chunks and answers the page's requests.</summary>
internal sealed class WorkbookWebView(WebView2 control, FormulaReviewCache reviews) : IWorkbookView, IDisposable
{
    private WorkbookSnapshot? _workbook;
    private int _revision;
    private bool _disposed;
    private bool _transferring;
    private bool _reviewDeferred;

    /// <summary>What the page reports: dropped files and requests. Subscribe before <see cref="InitializeAsync"/>.</summary>
    public ViewerMessages Messages { get; } = new();

    public async Task InitializeAsync()
    {
        await control.EnsureCoreWebView2Async();
        Messages.FormulaReviewRequested += () => _ = ShowReviewAsync();
        Messages.Attach(control.CoreWebView2);
        await ViewerPage.LoadAsync(control);
    }

    public async Task ShowWorkbookAsync(WorkbookSnapshot workbook, Action<int, int>? progress = null,
        bool keepPosition = false, CancellationToken cancellationToken = default)
    {
        var nextRevision = _revision + 1;
        _transferring = true;
        try
        {
            await TransferAsync(workbook, nextRevision, progress, keepPosition, cancellationToken);
            _workbook = workbook;
            _revision = nextRevision;
        }
        catch
        {
            await CancelTransferAsync(nextRevision);
            throw;
        }
        finally
        {
            _transferring = false;
            AnswerDeferredReview();
        }
    }

    /// <summary>Sends the workbook to the page: its header, its cells in chunks, then the request to show it.</summary>
    private async Task TransferAsync(WorkbookSnapshot workbook, int revision, Action<int, int>? progress,
        bool keepPosition, CancellationToken cancellationToken)
    {
        var header = await Task.Run(() => WorkbookTransfer.CreateHeader(workbook));
        var total = workbook.Sheets.Sum(sheet => sheet.Cells.Length);
        var sent = 0;

        await ExecuteTransferStepAsync($"window.beginWorkbookTransfer({header},{revision})");
        progress?.Invoke(0, total);
        for (var sheet = 0; sheet < workbook.Sheets.Length; sheet++)
        {
            var cells = workbook.Sheets[sheet].Cells;
            for (var offset = 0; offset < cells.Length;)
            {
                // Between chunks the previous workbook is still on screen, so a cancel can stop cleanly here.
                cancellationToken.ThrowIfCancellationRequested();
                var start = offset;
                var (json, count) = await Task.Run(() => WorkbookTransfer.CreateChunk(cells, start));
                await ExecuteTransferStepAsync($"window.appendWorkbookCells({revision},{sheet},{start},{json})");
                offset += count;
                sent += count;
                progress?.Invoke(sent, total);
            }
        }

        cancellationToken.ThrowIfCancellationRequested();
        await ExecuteTransferStepAsync($"window.finishWorkbookTransfer({revision},{(keepPosition ? "true" : "false")})");
    }

    /// <summary>Answers a review request that arrived during the transfer, now that the revision is settled.</summary>
    private void AnswerDeferredReview()
    {
        if (!_reviewDeferred)
            return;
        _reviewDeferred = false;
        _ = ShowReviewAsync();
    }

    private async Task ExecuteTransferStepAsync(string script)
    {
        ObjectDisposedException.ThrowIf(_disposed, this);
        if (await control.CoreWebView2.ExecuteScriptAsync(script) != "true")
            throw new InvalidOperationException("シートの表示に失敗しました。");
    }

    private async Task CancelTransferAsync(int nextRevision)
    {
        if (_disposed)
            return;

        try
        {
            await control.CoreWebView2.ExecuteScriptAsync($"window.cancelWorkbookTransfer({nextRevision})");
        }
        catch (Exception ex) when (ex is InvalidOperationException or System.Runtime.InteropServices.COMException)
        {
            // Keep the original failure if WebView2 closed during a transfer.
        }
    }

    public async Task<bool> SwitchSheetAsync(int step)
    {
        var script = step < 0 ? "window.switchSheet(-1)" : "window.switchSheet(1)";
        if (await control.CoreWebView2.ExecuteScriptAsync(script) != "true")
            return false;
        // The shortcut may come from a toolbar button; continue in the sheet that is now shown.
        if (!_disposed)
            control.Focus();
        return true;
    }

    public async Task<ReportStartCell?> SelectedCellAsync()
    {
        var json = await control.CoreWebView2.ExecuteScriptAsync("window.selectedCellForReport?.() ?? null");
        return JsonSerializer.Deserialize<ReportStartCell>(json, WorkbookWireJson.Options);
    }

    public void Dispose()
    {
        _disposed = true;
        control.Dispose();
    }

    private async Task ShowReviewAsync()
    {
        if (_disposed)
            return;

        // The viewer may already show the incoming workbook before this side records it.
        // Answer once the transfer settles so the request is not dropped against a stale revision.
        if (_transferring)
        {
            _reviewDeferred = true;
            return;
        }

        if (_workbook is not { } source)
            return;

        var requestedRevision = _revision;
        var payload = await reviews.GetPayloadAsync(source);

        if (_disposed || requestedRevision != _revision || !ReferenceEquals(_workbook, source))
            return;

        await SendReviewAsync(requestedRevision, payload);
    }

    private async Task SendReviewAsync(int revision, string payload)
    {
        try
        {
            await control.CoreWebView2.ExecuteScriptAsync($"window.receiveFormulaReview({revision},{payload})");
        }
        catch (Exception ex) when (ex is InvalidOperationException or System.Runtime.InteropServices.COMException)
        {
            // The viewer closed or disconnected while the scan was running.
        }
    }
}
