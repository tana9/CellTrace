using System.IO;
using System.Windows;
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
    private readonly string? startupPath;
    private bool closing;

    internal MainWindow(OpenWorkbook openWorkbook, ExportWorkbookReport exportReport, ReviewWorkbook review,
        string? startupPath = null)
    {
        InitializeComponent();
        state = new MainWindowViewModel(openWorkbook, exportReport);
        this.startupPath = startupPath;
        viewer = new WorkbookWebView(Preview, review);
        viewer.WorkbookDropped += path => _ = state.OpenAsync(path);
        viewer.InvalidDrop += state.ReportInvalidDrop;
        DataContext = state;
        RestorePlacement();
        Loaded += InitializeOnLoad;
        Closing += (_, _) => SavePlacement();
        Closed += CloseViewer;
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
            if (closing)
                return;

            state.AttachView(viewer);
        }
        catch (WebView2RuntimeNotFoundException)
        {
            state.ReportViewUnavailable("Microsoft Edge WebView2 Runtime が必要です。");
            return;
        }
        catch (Exception ex)
        {
            state.ReportViewUnavailable($"画面を初期化できません: {ex.Message}");
            return;
        }

        // A workbook passed on the command line ("Open with", file association, drop onto the EXE).
        if (startupPath is not null)
            await state.OpenAsync(startupPath);
    }

    private async void Window_PreviewKeyDown(object sender, KeyEventArgs e)
    {
        if (closing || Keyboard.Modifiers != ModifierKeys.Control)
            return;

        if (e.Key == Key.O)
        {
            e.Handled = true;
            await OpenWithDialogAsync();
            return;
        }

        if (e.Key is not (Key.PageUp or Key.PageDown) || !state.IsReady || state.IsBusy)
            return;

        e.Handled = true;
        try
        {
            if (await viewer.SwitchSheetAsync(e.Key == Key.PageUp ? -1 : 1) && !closing)
                Preview.Focus();
        }
        catch (Exception ex) when (ex is InvalidOperationException or System.Runtime.InteropServices.COMException)
        {
            state.Status = "シートを切り替えられませんでした。";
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

        var dialog = new OpenFileDialog { Filter = "Excel ブック (*.xlsx)|*.xlsx", Multiselect = false };
        if (dialog.ShowDialog(this) == true)
            await state.OpenAsync(dialog.FileName);
    }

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
        && string.Equals(Path.GetExtension(paths[0]), ".xlsx", StringComparison.OrdinalIgnoreCase) ? paths[0] : null;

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
