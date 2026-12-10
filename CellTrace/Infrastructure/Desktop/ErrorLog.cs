using System.IO;
using System.Text;
using CellTrace.Application.Desktop;

namespace CellTrace.Infrastructure.Desktop;

/// <summary>
/// Records unexpected failures to a local text file so they can be investigated later.
/// Only the error and its context are written. Cell values are never logged on purpose, though an error
/// message can quote a file name or a formula. The file stays on this computer.
/// </summary>
internal sealed class ErrorLog(string path) : IErrorLog
{
    internal const long MaximumBytes = 1_000_000;
    private static readonly Lock Gate = new();

    public string Path { get; } = path;

    public void Write(string context, Exception error)
    {
        var entry = Entry(context, error);
        lock (Gate)
        {
            try
            {
                Directory.CreateDirectory(System.IO.Path.GetDirectoryName(Path)!);
                RotateWhenFull();
                File.AppendAllText(Path, entry);
            }
            catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
            {
                // Logging must never turn into a second failure.
            }
        }
    }

    private static string Entry(string context, Exception error) => new StringBuilder()
        .Append(DateTimeOffset.Now.ToString("yyyy-MM-dd HH:mm:ss zzz")).Append(" CellTrace ").Append(AppInfo.FullVersion)
        .Append(" — ").AppendLine(context)
        .AppendLine(error.ToString())
        .AppendLine()
        .ToString();

    // Keep one previous file so the log cannot grow without bound.
    private void RotateWhenFull()
    {
        if (File.Exists(Path) && new FileInfo(Path).Length > MaximumBytes)
            File.Move(Path, Path + ".old", overwrite: true);
    }
}
