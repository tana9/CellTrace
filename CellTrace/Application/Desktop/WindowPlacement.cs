namespace CellTrace.Application.Desktop;

/// <summary>The main window's last normal bounds.</summary>
internal sealed record WindowPlacement(double Left, double Top, double Width, double Height, bool Maximized)
{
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

