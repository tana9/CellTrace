using System.Diagnostics;
using System.IO;

namespace CellTrace.Presentation;

/// <summary>Shows files to the user in Windows Explorer.</summary>
internal static class FileExplorer
{
    /// <summary>Opens Explorer with the file selected, or its folder when the file does not exist yet.</summary>
    public static void Reveal(string path)
    {
        try
        {
            if (File.Exists(path))
            {
                Process.Start(new ProcessStartInfo("explorer.exe", $"/select,\"{path}\"") { UseShellExecute = true });
                return;
            }
            var folder = Path.GetDirectoryName(path)!;
            Directory.CreateDirectory(folder);
            Process.Start(new ProcessStartInfo(folder) { UseShellExecute = true });
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or System.ComponentModel.Win32Exception)
        {
            // Nothing else to offer.
        }
    }
}
