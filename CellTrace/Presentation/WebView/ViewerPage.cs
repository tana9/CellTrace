using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.Wpf;

namespace CellTrace.Presentation.WebView;

/// <summary>
/// Loads the embedded viewer page into a WebView2 control, locked down to that page: no other navigation,
/// new windows, browser keys, host objects or developer tools.
/// </summary>
internal static class ViewerPage
{
    // The page is served from memory and usually loads in well under a second, but a busy machine
    // (updates, installs, waking from sleep) can delay the WebView2 browser process for much longer.
    private static readonly TimeSpan NavigationTimeout = TimeSpan.FromSeconds(60);

    public static async Task LoadAsync(WebView2 control)
    {
        var view = control.CoreWebView2;
        var loaded = false;
        control.AllowExternalDrop = true;
        view.Profile.PreferredColorScheme = CoreWebView2PreferredColorScheme.Light;
        view.Settings.IsWebMessageEnabled = true;
        view.Settings.AreHostObjectsAllowed = false;
        view.Settings.AreDevToolsEnabled = false;
        // Browser keys such as F5, Ctrl+R and Ctrl+P would reload or print the viewer and drop the workbook.
        // The window handles F5 itself (reload the workbook file).
        view.Settings.AreBrowserAcceleratorKeysEnabled = false;
        view.NewWindowRequested += (_, args) => args.Handled = true;
        // Only the first navigation to the viewer page is allowed; a reload would lose the workbook.
        view.NavigationStarting += (_, args) =>
            args.Cancel = loaded || !string.Equals(args.Uri, ViewerAssets.PageUrl, StringComparison.Ordinal);
        ViewerAssets.Install(view);

        await NavigateAsync(view);
        loaded = true;
        if (await view.ExecuteScriptAsync("typeof window.beginWorkbookTransfer") != "\"function\"")
            throw new InvalidOperationException("参照ビューを初期化できません。");
    }

    private static async Task NavigateAsync(CoreWebView2 view)
    {
        var navigated = new TaskCompletionSource<CoreWebView2NavigationCompletedEventArgs>(
            TaskCreationOptions.RunContinuationsAsynchronously);
        ulong? navigationId = null;

        // Follow our own navigation by its id, so that a failure ends the wait at once with its cause.
        // (A failed load does not leave the page's address in Source, so waiting on Source only times out.)
        void Start(object? sender, CoreWebView2NavigationStartingEventArgs args)
        {
            if (navigationId is null && string.Equals(args.Uri, ViewerAssets.PageUrl, StringComparison.Ordinal))
                navigationId = args.NavigationId;
        }

        void Complete(object? sender, CoreWebView2NavigationCompletedEventArgs args)
        {
            if (args.NavigationId == navigationId)
                navigated.TrySetResult(args);
        }

        view.NavigationStarting += Start;
        view.NavigationCompleted += Complete;
        try
        {
            view.Navigate(ViewerAssets.PageUrl);
            CoreWebView2NavigationCompletedEventArgs result;
            try
            {
                result = await navigated.Task.WaitAsync(NavigationTimeout);
            }
            catch (TimeoutException ex)
            {
                throw new TimeoutException(
                    $"画面の読み込みが {NavigationTimeout.TotalSeconds:0} 秒以内に終わりませんでした。アプリを起動し直してください。", ex);
            }
            if (!result.IsSuccess)
                throw new InvalidOperationException($"画面の読み込みに失敗しました ({result.WebErrorStatus}, HTTP {result.HttpStatusCode})。");
        }
        finally
        {
            view.NavigationStarting -= Start;
            view.NavigationCompleted -= Complete;
        }
    }
}
