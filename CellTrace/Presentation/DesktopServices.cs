using CellTrace.Application.Desktop;

namespace CellTrace.Presentation;

/// <summary>The per-user storage and OS services the main window uses. The app supplies the implementations.</summary>
internal sealed record DesktopServices(
    IRecentWorkbooks RecentWorkbooks,
    IErrorLog ErrorLog,
    IWorkbookFileWatcher FileWatcher,
    IWindowPlacementStore WindowPlacement);
