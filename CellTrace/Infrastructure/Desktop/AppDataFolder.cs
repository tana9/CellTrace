using System.IO;

namespace CellTrace.Infrastructure.Desktop;

/// <summary>The per-user folder for the app's small settings and logs.</summary>
internal static class AppDataFolder
{
    public static string Path { get; } = System.IO.Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "CellTrace");

    public static string File(string name) => System.IO.Path.Combine(Path, name);
}
