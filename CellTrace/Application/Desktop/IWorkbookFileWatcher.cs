namespace CellTrace.Application.Desktop;

/// <summary>Reports when a workbook file is saved again.</summary>
internal interface IWorkbookFileWatcher
{
    /// <summary>
    /// Calls <paramref name="changed"/> (on any thread) when the file is written or replaced, until the result
    /// is disposed. Returns a handle that does nothing when the file cannot be watched.
    /// </summary>
    IDisposable Watch(string path, Action changed);

    /// <summary>
    /// The file's last write time and size, to compare before and after reading it; null when it cannot be read.
    /// It also finds a save that a watch reports late or, on a folder that cannot be watched, not at all.
    /// </summary>
    string? Stamp(string path);
}
