using System.IO;
using System.Text.Json;
using CellTrace.Application.Desktop;

namespace CellTrace.Infrastructure.Desktop;

/// <summary>Keeps the main window's bounds in a JSON file in the user's local app data.</summary>
internal sealed class WindowPlacementFile(string path) : IWindowPlacementStore
{
    public static WindowPlacementFile Default { get; } = new(AppDataFolder.File("window.json"));

    public WindowPlacement? Load()
    {
        try
        {
            return JsonSerializer.Deserialize<WindowPlacement>(File.ReadAllText(path));
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or JsonException)
        {
            return null; // A missing or damaged file just means the default size.
        }
    }

    public void Save(WindowPlacement placement)
    {
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(path)!);
            File.WriteAllText(path, JsonSerializer.Serialize(placement));
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            // Remembering the window is a convenience; never block closing the app for it.
        }
    }
}
