using System.Diagnostics;
using System.IO;
using CellTrace.Application.Desktop;

namespace CellTrace.Infrastructure.Desktop;

/// <summary>Shows files to the user in Windows Explorer.</summary>
internal sealed class FileExplorer : IFileExplorer
{
    public void Reveal(string path)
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
