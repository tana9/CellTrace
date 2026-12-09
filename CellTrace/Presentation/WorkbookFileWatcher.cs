using System.IO;

namespace CellTrace.Presentation;

/// <summary>Reports when the open workbook file is saved again, so the user can reload it.</summary>
internal static class WorkbookFileWatcher
{
    /// <summary>
    /// Calls <paramref name="changed"/> (on a background thread) when the file is written or replaced.
    /// Returns a no-op handle when the folder cannot be watched, such as on some network shares.
    /// </summary>
    public static IDisposable Watch(string path, Action changed)
    {
        try
        {
            var fullPath = Path.GetFullPath(path);
            var watcher = new FileSystemWatcher(Path.GetDirectoryName(fullPath)!, Path.GetFileName(fullPath))
            {
                NotifyFilter = NotifyFilters.LastWrite | NotifyFilters.Size | NotifyFilters.FileName
            };
            watcher.Changed += (_, _) => changed();
            watcher.Created += (_, _) => changed();
            // Excel saves to a temporary file and renames it over the original.
            watcher.Renamed += (_, e) =>
            {
                if (string.Equals(e.FullPath, fullPath, StringComparison.OrdinalIgnoreCase))
                    changed();
            };
            watcher.EnableRaisingEvents = true;
            return watcher;
        }
        catch (Exception ex) when (ex is IOException or ArgumentException or UnauthorizedAccessException or PlatformNotSupportedException)
        {
            return new Nothing();
        }
    }

    private sealed class Nothing : IDisposable
    {
        public void Dispose() { }
    }
}
