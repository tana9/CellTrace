using System.Windows;
using CellTrace.Application.Workbooks;
using CellTrace.Presentation;
using CellTrace.Presentation.ViewModels;
using CellTrace.Presentation.Views;

namespace CellTrace;

/// <summary>Builds the main window: its view model, and the services its XAML refers to as resources.</summary>
internal static class MainWindowComposition
{
    /// <summary>The resource keys the main window's XAML uses.</summary>
    internal const string WindowPlacementStoreKey = "WindowPlacementStore";
    internal const string FormulaReviewKey = "FormulaReview";

    public static (MainWindow Window, MainWindowViewModel State) Create(System.Windows.Application app,
        OpenWorkbook openWorkbook, ExportWorkbookReport exportReport, ReviewWorkbook review, DesktopServices services)
    {
        // The window's XAML reads these with StaticResource, so they must exist before it is created.
        app.Resources[WindowPlacementStoreKey] = services.WindowPlacement;
        app.Resources[FormulaReviewKey] = review;

        // File change notices arrive on a background thread; hand them to the UI thread.
        var dispatcher = app.Dispatcher;
        var state = new MainWindowViewModel(openWorkbook, exportReport, services.RecentWorkbooks,
            (path, changed) => services.FileWatcher.Watch(path, () => dispatcher.InvokeAsync(changed)),
            services.ErrorLog, new WorkbookDialogs());
        var window = new MainWindow { DataContext = state };
        return (window, state);
    }

    /// <summary>Handles a later launch: brings the window forward and opens its workbook, if any.</summary>
    public static void ReceiveFromOtherLaunch(Window window, MainWindowViewModel state, string path)
    {
        if (!window.IsVisible)
            return;

        if (window.WindowState == WindowState.Minimized)
            window.WindowState = WindowState.Normal;
        window.Activate();
        // Windows may refuse to move a background app to the front; a brief Topmost makes it visible anyway.
        window.Topmost = true;
        window.Topmost = false;
        if (path.Length > 0)
            _ = state.OpenAsync(path);
    }
}
