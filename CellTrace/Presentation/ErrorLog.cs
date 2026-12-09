using System.Diagnostics;
using System.IO;
using System.Text;

namespace CellTrace.Presentation;

/// <summary>
/// Records unexpected failures to a local text file so they can be investigated later.
/// Only the error and its context are written. Cell values are never logged on purpose, though an error
/// message can quote a file name or a formula. The file stays on this computer.
/// </summary>
internal sealed class ErrorLog(string path)
{
    internal const long MaximumBytes = 1_000_000;
    private static readonly Lock Gate = new();

    public static ErrorLog Default { get; } = new(AppInfo.DataFile(System.IO.Path.Combine("logs", "celltrace.log")));

    public string Path { get; } = path;

    /// <summary>Shows the log in Explorer (the file selected, or its folder before anything was logged).</summary>
    public void Reveal()
    {
        try
        {
            if (File.Exists(Path))
            {
                Process.Start(new ProcessStartInfo("explorer.exe", $"/select,\"{Path}\"") { UseShellExecute = true });
                return;
            }
            var folder = System.IO.Path.GetDirectoryName(Path)!;
            Directory.CreateDirectory(folder);
            Process.Start(new ProcessStartInfo(folder) { UseShellExecute = true });
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or System.ComponentModel.Win32Exception)
        {
            // Nothing else to offer; the path is shown in the message.
        }
    }

    public void Write(string context, Exception error)
    {
        var entry = new StringBuilder()
            .Append(DateTimeOffset.Now.ToString("yyyy-MM-dd HH:mm:ss zzz")).Append(" CellTrace ").Append(AppInfo.FullVersion)
            .Append(" — ").AppendLine(context)
            .AppendLine(error.ToString())
            .AppendLine()
            .ToString();
        lock (Gate)
        {
            try
            {
                Directory.CreateDirectory(System.IO.Path.GetDirectoryName(Path)!);
                // Keep one previous file so the log cannot grow without bound.
                if (File.Exists(Path) && new FileInfo(Path).Length > MaximumBytes)
                    File.Move(Path, Path + ".old", overwrite: true);
                File.AppendAllText(Path, entry);
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                // Logging must never turn into a second failure.
            }
        }
    }
}
