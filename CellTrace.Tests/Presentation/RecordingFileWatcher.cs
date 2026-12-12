using CellTrace.Application.Desktop;

namespace CellTrace.Tests.Presentation;

/// <summary>Records each watch and each stop; a test calls the change callbacks itself, as if on the UI thread.</summary>
internal sealed class RecordingFileWatcher : IWorkbookFileWatcher
{
    public List<(string Path, Action Changed)> Watched { get; } = [];

    public List<string> Stopped { get; } = [];

    /// <summary>Each file's stamp; a test changes it to save the file without a notice.</summary>
    public Dictionary<string, string> Stamps { get; } = [];

    public IDisposable Watch(string path, Action changed)
    {
        Watched.Add((path, changed));
        return new Stop(() => Stopped.Add(path));
    }

    public string? Stamp(string path) => Stamps.GetValueOrDefault(path);

    private sealed class Stop(Action stop) : IDisposable
    {
        public void Dispose() => stop();
    }
}
