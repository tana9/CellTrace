namespace CellTrace.Presentation.ViewModels;

/// <summary>One recently opened workbook as the recent list shows it.</summary>
internal sealed record RecentWorkbookEntry(string Path)
{
    public string FileName => System.IO.Path.GetFileName(Path);

    /// <summary>The containing folder's name, or the drive root for a file at the top of a drive.</summary>
    public string Folder => System.IO.Path.GetFileName(System.IO.Path.GetDirectoryName(Path)) is { Length: > 0 } folder
        ? folder
        : System.IO.Path.GetPathRoot(Path) ?? "";
}
