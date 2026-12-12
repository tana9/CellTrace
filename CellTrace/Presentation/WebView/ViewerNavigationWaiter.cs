namespace CellTrace.Presentation.WebView;

internal sealed class ViewerNavigationWaiter(string pageUrl, TimeSpan timeout)
{
    private readonly TaskCompletionSource<NavigationResult> _completed =
        new(TaskCreationOptions.RunContinuationsAsynchronously);
    private ulong? _navigationId;

    public void NavigationStarting(string uri, ulong navigationId)
    {
        if (_navigationId is null && string.Equals(uri, pageUrl, StringComparison.Ordinal))
            _navigationId = navigationId;
    }

    public void NavigationCompleted(ulong navigationId, bool isSuccess, string failureMessage)
    {
        if (_navigationId == navigationId)
            _completed.TrySetResult(new(isSuccess, failureMessage));
    }

    public async Task WaitAsync()
    {
        NavigationResult result;
        try
        {
            result = await _completed.Task.WaitAsync(timeout);
        }
        catch (TimeoutException ex)
        {
            throw new TimeoutException(
                $"画面の読み込みが {timeout.TotalSeconds:0.##} 秒以内に終わりませんでした。アプリを起動し直してください。", ex);
        }

        if (!result.IsSuccess)
            throw new InvalidOperationException(result.FailureMessage);
    }

    private sealed record NavigationResult(bool IsSuccess, string FailureMessage);
}
