using System.IO;
using CellTrace.Application.Workbooks;
using CellTrace.Domain.Workbooks;
using CellTrace.Presentation.ViewModels;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.Wpf;

namespace CellTrace.Presentation.WebView;

/// <summary>Shows workbooks in the viewer page: sends them in chunks and answers the page's requests.</summary>
internal sealed class WorkbookWebView(WebView2 control, FormulaReviewCache reviews) : IWorkbookView, IDisposable
{
    private const string PageUrl = ViewerAssets.PageUrl;
    private WorkbookSnapshot? _workbook;
    private int _revision;
    private bool _disposed;
    private bool _pageLoaded;
    private bool _transferring;
    private bool _reviewDeferred;

    public event Action<string>? WorkbookDropped;
    public event Action? InvalidDrop;

    public async Task InitializeAsync()
    {
        await control.EnsureCoreWebView2Async();
        var view = control.CoreWebView2;
        ConfigureLocalViewer(view);
        await NavigateAsync(view);
        _pageLoaded = true;
        if (await view.ExecuteScriptAsync("typeof window.beginWorkbookTransfer") != "\"function\"")
        {
            throw new InvalidOperationException("参照ビューを初期化できません。");
        }
    }

    public async Task ShowWorkbookAsync(WorkbookSnapshot workbook, Action<int, int>? progress = null,
        bool keepPosition = false, CancellationToken cancellationToken = default)
    {
        var nextRevision = _revision + 1;
        var header = await Task.Run(() => WorkbookTransfer.CreateHeader(workbook));
        var total = workbook.Sheets.Sum(sheet => sheet.Cells.Length);
        var sent = 0;

        _transferring = true;
        try
        {
            await ExecuteTransferStepAsync($"window.beginWorkbookTransfer({header},{nextRevision})");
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
                    await ExecuteTransferStepAsync($"window.appendWorkbookCells({nextRevision},{sheet},{start},{json})");
                    offset += count;
                    sent += count;
                    progress?.Invoke(sent, total);
                }
            }

            cancellationToken.ThrowIfCancellationRequested();
            await ExecuteTransferStepAsync($"window.finishWorkbookTransfer({nextRevision},{(keepPosition ? "true" : "false")})");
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
            if (_reviewDeferred)
            {
                _reviewDeferred = false;
                _ = ShowReviewAsync();
            }
        }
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

    public void Dispose()
    {
        _disposed = true;
        control.Dispose();
    }

    private void ConfigureLocalViewer(CoreWebView2 view)
    {
        control.AllowExternalDrop = true;
        view.Profile.PreferredColorScheme = CoreWebView2PreferredColorScheme.Light;
        view.Settings.IsWebMessageEnabled = true;
        view.WebMessageReceived += ReceiveMessage;
        view.Settings.AreHostObjectsAllowed = false;
        view.Settings.AreDevToolsEnabled = false;
        // Browser keys such as F5, Ctrl+R and Ctrl+P would reload or print the viewer and drop the workbook.
        // The window handles F5 itself (reload the workbook file).
        view.Settings.AreBrowserAcceleratorKeysEnabled = false;
        view.NewWindowRequested += (_, args) => args.Handled = true;
        // Only the first navigation to the viewer page is allowed; a reload would lose the workbook.
        view.NavigationStarting += (_, args) =>
            args.Cancel = _pageLoaded || !string.Equals(args.Uri, PageUrl, StringComparison.Ordinal);
        ViewerAssets.Install(view);
    }

    private async void ReceiveMessage(object? sender, CoreWebView2WebMessageReceivedEventArgs args)
    {
        if (!string.Equals(args.Source, PageUrl, StringComparison.Ordinal))
        {
            return;
        }

        if (args.WebMessageAsJson == $"\"{ViewerCommands.FormulaReview}\"")
        {
            await ShowReviewAsync();
            return;
        }

        if (args.WebMessageAsJson == $"\"{ViewerCommands.InvalidDrop}\"")
        {
            InvalidDrop?.Invoke();
            return;
        }

        if (args.WebMessageAsJson != $"\"{ViewerCommands.WorkbookDrop}\""
            || args.AdditionalObjects is not { Count: 1 } objects
            || objects[0] is not CoreWebView2File file)
        {
            return;
        }

        // Accept only the path supplied by WebView2 for a user-dropped file, never a JSON path.
        if (WorkbookFormats.IsSupported(file.Path))
        {
            WorkbookDropped?.Invoke(file.Path);
        }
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

        try
        {
            await control.CoreWebView2.ExecuteScriptAsync($"window.receiveFormulaReview({requestedRevision},{payload})");
        }
        catch (Exception ex) when (ex is InvalidOperationException or System.Runtime.InteropServices.COMException)
        {
            // The viewer closed or disconnected while the scan was running.
        }
    }

    private static async Task NavigateAsync(CoreWebView2 view)
    {
        var navigated = new TaskCompletionSource<CoreWebView2NavigationCompletedEventArgs>(
            TaskCreationOptions.RunContinuationsAsynchronously);

        void Complete(object? sender, CoreWebView2NavigationCompletedEventArgs args)
        {
            if (string.Equals(view.Source, PageUrl, StringComparison.Ordinal))
            {
                navigated.TrySetResult(args);
            }
        }

        view.NavigationCompleted += Complete;
        try
        {
            view.Navigate(PageUrl);
            var result = await navigated.Task.WaitAsync(TimeSpan.FromSeconds(15));
            if (!result.IsSuccess)
            {
                throw new InvalidOperationException($"画面の読み込みに失敗しました ({result.WebErrorStatus}, HTTP {result.HttpStatusCode})。");
            }
        }
        finally
        {
            view.NavigationCompleted -= Complete;
        }
    }

}
