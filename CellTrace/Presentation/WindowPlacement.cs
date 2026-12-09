using System.IO;
using System.Text.Json;

namespace CellTrace.Presentation;

/// <summary>The main window's last normal bounds, kept in the user's local app data.</summary>
internal sealed record WindowPlacement(double Left, double Top, double Width, double Height, bool Maximized)
{
    private static readonly string DefaultPath = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "CellTrace", "window.json");

    public static WindowPlacement? Load(string? path = null)
    {
        try
        {
            return JsonSerializer.Deserialize<WindowPlacement>(File.ReadAllText(path ?? DefaultPath));
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or JsonException)
        {
            return null; // A missing or damaged file just means the default size.
        }
    }

    public void Save(string? path = null)
    {
        var target = path ?? DefaultPath;
        try
        {
            Directory.CreateDirectory(Path.GetDirectoryName(target)!);
            File.WriteAllText(target, JsonSerializer.Serialize(this));
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException)
        {
            // Remembering the window is a convenience; never block closing the app for it.
        }
    }

    /// <summary>
    /// Returns bounds usable on the current desktop, or null when the saved window would be off screen
    /// (for example after a monitor was disconnected) or smaller than the window allows.
    /// </summary>
    public WindowPlacement? FitTo(double screenLeft, double screenTop, double screenWidth, double screenHeight,
        double minWidth, double minHeight)
    {
        if (!double.IsFinite(Left) || !double.IsFinite(Top) || !double.IsFinite(Width) || !double.IsFinite(Height)
            || Width < minWidth || Height < minHeight)
            return null;

        // Require the title bar area to be reachable so the window can always be moved back.
        const double visibleMargin = 80;
        var onScreen = Left + Width - visibleMargin >= screenLeft && Left + visibleMargin <= screenLeft + screenWidth
            && Top >= screenTop && Top + visibleMargin <= screenTop + screenHeight;
        return onScreen ? this with { Width = Math.Min(Width, screenWidth), Height = Math.Min(Height, screenHeight) } : null;
    }
}
