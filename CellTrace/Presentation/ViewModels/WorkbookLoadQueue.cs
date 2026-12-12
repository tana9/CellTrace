namespace CellTrace.Presentation.ViewModels;

/// <summary>
/// The workbook loads of one window. At most one load runs. The newest request wins: a request made while a load runs
/// stops that load and waits to open next, and a request made before the window can show workbooks waits for it.
/// </summary>
internal sealed class WorkbookLoadQueue
{
    private CancellationTokenSource? _running;
    private string? _waiting;

    public bool IsRunning => _running is not null;

    /// <summary>Starts a load; the token stops it. Call <see cref="End"/> once it has finished either way.</summary>
    public CancellationToken Begin()
    {
        _running = new CancellationTokenSource();
        return _running.Token;
    }

    public void End()
    {
        _running?.Dispose();
        _running = null;
    }

    /// <summary>Stops the running load at once.</summary>
    public void Cancel() => _running?.Cancel();

    /// <summary>Keeps the workbook to open next, in place of any kept before, and stops the running load.</summary>
    public void Wait(string path)
    {
        _waiting = path;
        // Cancel() would finish the running load right here and open this request before a request made just after it
        // is seen; CancelAsync lets the load finish later on the UI thread, so the newest request wins.
        if (_running is { } running)
            _ = running.CancelAsync();
    }

    /// <summary>The workbook kept to open next, which is then forgotten; none when nothing waits.</summary>
    public string? TakeWaiting()
    {
        var path = _waiting;
        _waiting = null;
        return path;
    }
}
