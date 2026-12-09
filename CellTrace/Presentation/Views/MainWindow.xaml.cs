using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using CellTrace.Application.Workbooks;
using CellTrace.Presentation.ViewModels;
using CellTrace.Presentation.WebView;
using CommunityToolkit.Mvvm.Input;
using Microsoft.Web.WebView2.Core;

namespace CellTrace.Presentation.Views;

/// <summary>
/// Hosts the viewer, forwards drag and drop and shortcuts to the view model and remembers the window position.
/// Workflows, commands and status text live in <see cref="MainWindowViewModel"/>; dialogs in <see cref="WorkbookDialogs"/>.
/// </summary>
public partial class MainWindow : Window
{
    private readonly MainWindowViewModel state;
    private readonly WorkbookWebView viewer;
    private bool closing;

    internal MainWindow(OpenWorkbook openWorkbook, ExportWorkbookReport exportReport, ReviewWorkbook review,
        string? startupPath = null)
    {
        InitializeComponent();
        // File change notices arrive on a background thread; hand them to the UI thread.
        state = new MainWindowViewModel(openWorkbook, exportReport,
            watchFile: (path, changed) => WorkbookFileWatcher.Watch(path, () => Dispatcher.InvokeAsync(changed)),
            dialogs: new WorkbookDialogs(this));
        viewer = new WorkbookWebView(Preview, review);
        viewer.WorkbookDropped += path => _ = state.OpenAsync(path);
        viewer.InvalidDrop += state.ReportInvalidDrop;
        DataContext = state;
        RestorePlacement();
        // A workbook passed on the command line ("Open with", file association, drop onto the EXE)
        // waits in the view model until the viewer is ready.
        if (startupPath is not null)
            _ = state.OpenAsync(startupPath);
        Loaded += InitializeOnLoad;
        Closing += (_, _) => SavePlacement();
        Closed += CloseViewer;
    }

    /// <summary>Handles a later launch: brings this window forward and opens its workbook, if any.</summary>
    internal void ReceiveFromOtherLaunch(string path)
    {
        if (closing)
            return;

        if (WindowState == WindowState.Minimized)
            WindowState = WindowState.Normal;
        Activate();
        // Windows may refuse to move a background app to the front; a brief Topmost makes it visible anyway.
        Topmost = true;
        Topmost = false;
        if (path.Length > 0)
            _ = state.OpenAsync(path);
    }

    private async void InitializeOnLoad(object sender, RoutedEventArgs e)
    {
        Loaded -= InitializeOnLoad;
        try
        {
            await viewer.InitializeAsync();
        }
        catch (WebView2RuntimeNotFoundException)
        {
            state.ReportViewUnavailable("Microsoft Edge WebView2 Runtime が必要です。");
            return;
        }
        catch (Exception ex)
        {
            ErrorLog.Default.Write("画面の初期化", ex);
            state.ReportViewUnavailable($"画面を初期化できません: {ex.Message}");
            return;
        }

        if (!closing)
            await state.AttachViewAsync(viewer);
    }

    private async void Window_PreviewKeyDown(object sender, KeyEventArgs e)
    {
        if (closing)
            return;

        if (e.Key == Key.F5 && Keyboard.Modifiers == ModifierKeys.None)
        {
            e.Handled = true;
            await ExecuteAsync(state.ReloadCommand);
            return;
        }

        if (Keyboard.Modifiers != ModifierKeys.Control)
            return;

        if (e.Key == Key.O)
        {
            e.Handled = true;
            await ExecuteAsync(state.OpenCommand);
        }
        else if (e.Key is Key.PageUp or Key.PageDown)
        {
            e.Handled = true;
            if (await state.SwitchSheetAsync(e.Key == Key.PageUp ? -1 : 1) && !closing)
                Preview.Focus();
        }
    }

    private void CloseViewer(object? sender, EventArgs e)
    {
        closing = true;
        state.Close();
        viewer.Dispose();
    }

    private static async Task ExecuteAsync(IAsyncRelayCommand command)
    {
        if (command.CanExecute(null))
            await command.ExecuteAsync(null);
    }

    /// <summary>Opens the recent list under its button. The list is built when shown, from the view model's entries.</summary>
    private void Recent_Click(object sender, RoutedEventArgs e)
    {
        var menu = new ContextMenu { PlacementTarget = RecentButton, Placement = PlacementMode.Bottom };
        foreach (var entry in state.RecentWorkbookEntries)
        {
            menu.Items.Add(new MenuItem
            {
                // A leading underscore would become an access key; keep file names literal.
                Header = new TextBlock { Text = entry.FileName },
                ToolTip = entry.Path,
                InputGestureText = entry.Folder,
                Command = state.OpenRecentCommand,
                CommandParameter = entry.Path
            });
        }

        if (menu.Items.Count == 0)
        {
            menu.Items.Add(new MenuItem { Header = "最近開いたブックはありません", IsEnabled = false });
        }
        else
        {
            menu.Items.Add(new Separator());
            menu.Items.Add(new MenuItem { Header = "一覧を消去", Command = state.ClearRecentWorkbooksCommand });
        }
        menu.IsOpen = true;
    }

    private void Drop_DragOver(object sender, DragEventArgs e)
    {
        e.Effects = state.PreviewDrop(DroppedFiles(e.Data)) ? DragDropEffects.Copy : DragDropEffects.None;
        e.Handled = true;
    }

    private void Drop_DragLeave(object sender, DragEventArgs e) => state.CancelDrop();

    private async void Drop_File(object sender, DragEventArgs e)
    {
        e.Handled = true;
        await state.DropAsync(DroppedFiles(e.Data));
    }

    private static string[]? DroppedFiles(IDataObject data) =>
        data.GetDataPresent(DataFormats.FileDrop) ? data.GetData(DataFormats.FileDrop) as string[] : null;

    private void RestorePlacement()
    {
        var saved = WindowPlacement.Load()?.FitTo(SystemParameters.VirtualScreenLeft, SystemParameters.VirtualScreenTop,
            SystemParameters.VirtualScreenWidth, SystemParameters.VirtualScreenHeight, MinWidth, MinHeight);
        if (saved is null)
            return;

        WindowStartupLocation = WindowStartupLocation.Manual;
        (Left, Top, Width, Height) = (saved.Left, saved.Top, saved.Width, saved.Height);
        if (saved.Maximized)
            WindowState = WindowState.Maximized;
    }

    private void SavePlacement()
    {
        // RestoreBounds keeps the normal size while the window is maximized or minimized.
        var bounds = WindowState == WindowState.Normal ? new Rect(Left, Top, Width, Height) : RestoreBounds;
        if (!bounds.IsEmpty)
            new WindowPlacement(bounds.Left, bounds.Top, bounds.Width, bounds.Height,
                WindowState == WindowState.Maximized).Save();
    }
}
