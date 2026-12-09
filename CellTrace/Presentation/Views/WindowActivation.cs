using System.Windows;

namespace CellTrace.Presentation.Views;

internal static class WindowActivation
{
    /// <summary>Restores the window from the taskbar and puts it in front of other apps' windows.</summary>
    public static void BringToFront(this Window window)
    {
        if (window.WindowState == WindowState.Minimized)
            window.WindowState = WindowState.Normal;
        window.Activate();
        // Windows may refuse to move a background app to the front; a brief Topmost makes it visible anyway.
        window.Topmost = true;
        window.Topmost = false;
    }
}
