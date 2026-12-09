namespace CellTrace.Application.Desktop;

/// <summary>Shows files to the user in the system's file manager.</summary>
internal interface IFileExplorer
{
    /// <summary>Shows the file selected, or its folder when the file does not exist yet. Failures are ignored.</summary>
    void Reveal(string path);
}
