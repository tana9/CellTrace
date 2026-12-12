using System.Windows.Threading;
using CellTrace.Application.Desktop;

namespace CellTrace.Presentation;

/// <summary>Hands file change notices to the UI thread, where the view models expect them.</summary>
internal sealed class DispatcherFileWatcher(IWorkbookFileWatcher inner, Dispatcher dispatcher) : IWorkbookFileWatcher
{
    public IDisposable Watch(string path, Action changed) =>
        inner.Watch(path, () => dispatcher.InvokeAsync(changed));

    public string? Stamp(string path) => inner.Stamp(path);
}
