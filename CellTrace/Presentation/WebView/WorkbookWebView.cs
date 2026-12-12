using System.Text.Json;
using CellTrace.Application.Viewer;
using CellTrace.Application.Workbooks;
using CellTrace.Domain.Workbooks;
using CellTrace.Presentation.ViewModels;
using Microsoft.Web.WebView2.Wpf;

namespace CellTrace.Presentation.WebView;

/// <summary>Shows workbooks in the viewer page: sends them in chunks, and passes the page's requests on.</summary>
internal sealed class WorkbookWebView : IWorkbookView, IDisposable
{
    private readonly WebView2 _control;
    private readonly FormulaReviewResponder _reviews;
    private WorkbookSnapshot? _workbook;
    private int _revision;
    private bool _disposed;

    public WorkbookWebView(WebView2 control, FormulaReviewCache reviews)
    {
        _control = control;
        _reviews = new FormulaReviewResponder(reviews, SendReviewAsync);
    }

    /// <summary>What the page reports: dropped files and requests. Subscribe before <see cref="InitializeAsync"/>.</summary>
    public ViewerMessages Messages { get; } = new();

    public async Task InitializeAsync()
    {
        await _control.EnsureCoreWebView2Async();
        Messages.FormulaReviewRequested += () => _ = _reviews.AnswerAsync();
        Messages.Attach(_control.CoreWebView2);
        await ViewerPage.LoadAsync(_control);
    }

    public async Task ShowWorkbookAsync(WorkbookSnapshot workbook, Action<int, int>? progress = null,
        bool keepPosition = false, CancellationToken cancellationToken = default)
    {
        var nextRevision = _revision + 1;
        _reviews.BeginTransfer();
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
            _ = _reviews.EndTransfer(_workbook, _revision);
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

    private async Task ExecuteTransferStepAsync(string script)
    {
        ObjectDisposedException.ThrowIf(_disposed, this);
        if (await _control.CoreWebView2.ExecuteScriptAsync(script) != "true")
            throw new InvalidOperationException("シートの表示に失敗しました。");
    }

    private async Task CancelTransferAsync(int nextRevision)
    {
        if (_disposed)
            return;

        try
        {
            await _control.CoreWebView2.ExecuteScriptAsync($"window.cancelWorkbookTransfer({nextRevision})");
        }
        catch (Exception ex) when (ex is InvalidOperationException or System.Runtime.InteropServices.COMException)
        {
            // Keep the original failure if WebView2 closed during a transfer.
        }
    }

    public async Task<bool> SwitchSheetAsync(int step)
    {
        var script = step < 0 ? "window.switchSheet(-1)" : "window.switchSheet(1)";
        if (await RunAsync(script) != "true")
            return false;
        // The shortcut may come from a toolbar button; continue in the sheet that is now shown.
        if (!_disposed)
            _control.Focus();
        return true;
    }

    public async Task<ReportStartCell?> SelectedCellAsync()
    {
        var json = await RunAsync("window.selectedCellForReport?.() ?? null");
        try
        {
            return JsonSerializer.Deserialize<ReportStartCell>(json, WorkbookWireJson.Options);
        }
        catch (JsonException ex)
        {
            throw new WorkbookViewException(ex);
        }
    }

    /// <summary>Runs a script in the page; a page that has closed or failed is reported as <see cref="WorkbookViewException"/>.</summary>
    private async Task<string> RunAsync(string script)
    {
        try
        {
            ObjectDisposedException.ThrowIf(_disposed, this);
            return await _control.CoreWebView2.ExecuteScriptAsync(script);
        }
        catch (Exception ex) when (ex is InvalidOperationException or ObjectDisposedException
            or System.Runtime.InteropServices.COMException)
        {
            throw new WorkbookViewException(ex);
        }
    }

    public void Dispose()
    {
        _disposed = true;
        _control.Dispose();
    }

    /// <summary>Sends a review to the page, unless the page has closed in the meantime.</summary>
    private async Task SendReviewAsync(int revision, string payload)
    {
        if (_disposed)
            return;
        try
        {
            await _control.CoreWebView2.ExecuteScriptAsync($"window.receiveFormulaReview({revision},{payload})");
        }
        catch (Exception ex) when (ex is InvalidOperationException or System.Runtime.InteropServices.COMException)
        {
            // The viewer closed or disconnected while the scan was running.
        }
    }
}
