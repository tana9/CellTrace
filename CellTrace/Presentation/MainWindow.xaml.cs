using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using CellTrace.Application.Workbooks;
using CellTrace.Presentation.WebView;
using Microsoft.Web.WebView2.Core;
using Microsoft.Win32;

namespace CellTrace.Presentation;

/// <summary>
/// Hosts the viewer and turns user input into view model calls: dialogs, drag and drop, shortcuts
/// and the remembered window position. Workflows and status text live in <see cref="MainWindowViewModel"/>.
/// </summary>
public partial class MainWindow : Window
{
    private static readonly SolidColorBrush NormalDropOutline = CreateNormalDropOutline();
    private readonly MainWindowViewModel state;
    private readonly WorkbookWebView viewer;
    private bool closing;

    internal MainWindow(OpenWorkbook openWorkbook, ExportWorkbookReport exportReport, ReviewWorkbook review,
        string? startupPath = null)
    {
        InitializeComponent();
        // File change notices arrive on a background thread; hand them to the UI thread.
        state = new MainWindowViewModel(openWorkbook, exportReport,
            watchFile: (path, changed) => WorkbookFileWatcher.Watch(path, () => Dispatcher.InvokeAsync(changed)));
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

    private static SolidColorBrush CreateNormalDropOutline()
    {
        var brush = new SolidColorBrush(Color.FromRgb(88, 149, 124));
        brush.Freeze();
        return brush;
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
            if (state.ReloadCommand.CanExecute(null))
                await state.ReloadCommand.ExecuteAsync(null);
            return;
        }

        if (Keyboard.Modifiers != ModifierKeys.Control)
            return;

        if (e.Key == Key.O)
        {
            e.Handled = true;
            await OpenWithDialogAsync();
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

    private async void Open_Click(object sender, RoutedEventArgs e) => await OpenWithDialogAsync();

    private async Task OpenWithDialogAsync()
    {
        if (!state.CanOpenWorkbook)
            return;

        var dialog = new OpenFileDialog
        {
            Filter = $"Excel ブック ({WorkbookFormats.Pattern})|{WorkbookFormats.Pattern}",
            Multiselect = false
        };
        if (state.WorkbookPath is { } current)
            dialog.InitialDirectory = Path.GetDirectoryName(current);
        if (dialog.ShowDialog(this) == true)
            await state.OpenAsync(dialog.FileName);
    }

    private void Recent_Click(object sender, RoutedEventArgs e)
    {
        var menu = new ContextMenu { PlacementTarget = RecentButton, Placement = PlacementMode.Bottom };
        foreach (var path in state.RecentWorkbooks)
        {
            var item = new MenuItem
            {
                // A leading underscore would become an access key; keep file names literal.
                Header = new TextBlock { Text = Path.GetFileName(path) },
                ToolTip = path,
                InputGestureText = ShortFolder(path)
            };
            item.Click += async (_, _) => await state.OpenAsync(path);
            menu.Items.Add(item);
        }

        if (menu.Items.Count == 0)
        {
            menu.Items.Add(new MenuItem { Header = "最近開いたブックはありません", IsEnabled = false });
        }
        else
        {
            menu.Items.Add(new Separator());
            var clear = new MenuItem { Header = "一覧を消去" };
            clear.Click += (_, _) => state.ClearRecentWorkbooks();
            menu.Items.Add(clear);
        }
        menu.IsOpen = true;
    }

    private static string ShortFolder(string path) =>
        Path.GetFileName(Path.GetDirectoryName(path)) is { Length: > 0 } folder ? folder : Path.GetPathRoot(path) ?? "";

    private async void Sample_Click(object sender, RoutedEventArgs e) => await state.OpenSampleAsync();

    private async void Export_Click(object sender, RoutedEventArgs e)
    {
        if (!state.CanExportReport || closing || state.Workbook is not { } workbook)
            return;

        var options = new ReportOptionsDialog(workbook) { Owner = this };
        if (options.ShowDialog() != true)
            return;

        var reportOptions = options.Options;
        var dialog = new SaveFileDialog
        {
            Title = "HTMLレポートの保存先を選ぶ",
            Filter = "HTML レポート (*.html)|*.html",
            DefaultExt = ".html",
            AddExtension = true,
            OverwritePrompt = true,
            FileName = Path.GetFileNameWithoutExtension(workbook.FileName) +
                (reportOptions.Format == WorkbookReportFormat.Interactive ? "-CellTrace-Viewer.html" : "-CellTrace.html")
        };
        if (dialog.ShowDialog(this) == true)
            await state.ExportAsync(dialog.FileName, reportOptions);
    }

    private void Drop_DragOver(object sender, DragEventArgs e)
    {
        var canDrop = state.CanOpenWorkbook && FindDroppedWorkbook(e.Data) is not null;
        e.Effects = canDrop ? DragDropEffects.Copy : DragDropEffects.None;
        SetNativeDropCue(canDrop);
        e.Handled = true;
    }

    private void Drop_DragLeave(object sender, DragEventArgs e) => SetNativeDropCue(false);

    private void SetNativeDropCue(bool active)
    {
        OpenDropOutline.Stroke = active ? Brushes.DodgerBlue : NormalDropOutline;
        OpenDropOutline.StrokeThickness = active ? 2 : 1.2;
        DropCue.Visibility = active ? Visibility.Visible : Visibility.Collapsed;
    }

    private async void Drop_File(object sender, DragEventArgs e)
    {
        SetNativeDropCue(false);
        e.Handled = true;
        if (!state.CanOpenWorkbook)
            return;

        if (FindDroppedWorkbook(e.Data) is string path)
            await state.OpenAsync(path);
        else
            state.ReportInvalidDrop();
    }

    private static string? FindDroppedWorkbook(IDataObject data) =>
        data.GetDataPresent(DataFormats.FileDrop) && data.GetData(DataFormats.FileDrop) is string[] { Length: 1 } paths
        && WorkbookFormats.IsSupported(paths[0]) ? paths[0] : null;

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
