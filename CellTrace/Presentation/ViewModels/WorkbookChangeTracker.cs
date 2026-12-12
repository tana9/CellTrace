using CellTrace.Application.Desktop;

namespace CellTrace.Presentation.ViewModels;

/// <summary>
/// Watches the shown workbook's file for saves. A workbook being loaded is watched before it is read,
/// so a save during loading is not missed, and its watch only replaces the shown one once it is on screen.
/// The file's stamp is also compared before and after reading: the watch's notice reaches the UI thread later, and
/// a folder that cannot be watched sends none.
/// </summary>
internal sealed class WorkbookChangeTracker(IWorkbookFileWatcher watcher, Action shownChanged) : IDisposable
{
    private Candidate? _shown;

    /// <summary>Starts watching a workbook that is about to be read. Pass it to <see cref="Show"/> or dispose it.</summary>
    public Candidate Watch(string path)
    {
        var candidate = new Candidate { Path = path, Stamp = watcher.Stamp(path) };
        candidate.Watcher = watcher.Watch(path, () =>
        {
            candidate.Changed = true;
            // A notification can already be queued when its watcher is replaced or disposed.
            if (ReferenceEquals(_shown, candidate))
                shownChanged();
        });
        return candidate;
    }

    /// <summary>
    /// Makes <paramref name="next"/> the shown workbook's watch (null for a workbook without a file) and stops the
    /// previous one. Returns whether the file was already saved again while it was being read.
    /// </summary>
    public bool Show(Candidate? next)
    {
        var previous = _shown;
        _shown = next;
        previous?.Dispose();
        return next is not null && (next.Changed || watcher.Stamp(next.Path) != next.Stamp);
    }

    public void Dispose()
    {
        _shown?.Dispose();
        _shown = null;
    }

    internal sealed class Candidate : IDisposable
    {
        internal IDisposable? Watcher { get; set; }
        internal bool Changed { get; set; }
        internal string Path { get; init; } = "";
        internal string? Stamp { get; init; }

        public void Dispose() => Watcher?.Dispose();
    }
}
