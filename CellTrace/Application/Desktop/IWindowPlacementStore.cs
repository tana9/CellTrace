namespace CellTrace.Application.Desktop;

/// <summary>Remembers the main window's bounds between runs.</summary>
internal interface IWindowPlacementStore
{
    /// <summary>The saved bounds, or null when none were saved or they cannot be read.</summary>
    WindowPlacement? Load();

    /// <summary>Saves the bounds; a failure is ignored, since remembering the window is a convenience.</summary>
    void Save(WindowPlacement placement);
}
