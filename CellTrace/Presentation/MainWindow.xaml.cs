using System.IO;
using System.Windows;
using System.Windows.Input;
using System.Windows.Media;
using CellTrace.Application.Workbooks;
using CellTrace.Domain.Workbooks;
using CellTrace.Presentation.WebView;
using Microsoft.Web.WebView2.Core;
using Microsoft.Win32;

namespace CellTrace.Presentation;

public partial class MainWindow : Window
{
    private const string SampleFileName = "SalesSample.xlsx";
    private static readonly SolidColorBrush NormalDropOutline = CreateNormalDropOutline();
    private readonly OpenWorkbook openWorkbook;
    private readonly ExportWorkbookReport exportReport;

    private static SolidColorBrush CreateNormalDropOutline()
    {
        var brush = new SolidColorBrush(Color.FromRgb(88, 149, 124));
        brush.Freeze();
        return brush;
    }
    private readonly MainWindowViewModel state = new();
    private readonly WorkbookWebView viewer;
    private bool closing;

    internal MainWindow(OpenWorkbook openWorkbook, ExportWorkbookReport exportReport, ReviewWorkbook review)
    {
        InitializeComponent();
        this.openWorkbook = openWorkbook;
        this.exportReport = exportReport;
        viewer = new WorkbookWebView(Preview, review);
        viewer.WorkbookDropped += OnWorkbookDropped;
        viewer.InvalidDrop += () => SetStatus(".xlsx ファイルを1つ選んでください。");
        DataContext = state;
        Loaded += InitializeOnLoad;
        Closed += CloseViewer;
    }

    private async void InitializeOnLoad(object sender, RoutedEventArgs e)
    {
        Loaded -= InitializeOnLoad;
        try
        {
            await viewer.InitializeAsync();
            if (closing)
            {
                return;
            }

            state.IsReady = true;
            state.Status = "";
        }
        catch (WebView2RuntimeNotFoundException)
        {
            SetStatus("Microsoft Edge WebView2 Runtime が必要です。");
        }
        catch (Exception ex)
        {
            SetStatus($"画面を初期化できません: {ex.Message}");
        }
    }

    private async void SheetShortcut_KeyDown(object sender, KeyEventArgs e)
    {
        if (!state.IsReady || state.IsBusy || closing
            || Keyboard.Modifiers != ModifierKeys.Control || e.Key is not (Key.PageUp or Key.PageDown))
        {
            return;
        }

        e.Handled = true;
        try
        {
            if (await viewer.SwitchSheetAsync(e.Key == Key.PageUp ? -1 : 1) && !closing)
            {
                Preview.Focus();
            }
        }
        catch (Exception ex) when (ex is InvalidOperationException or System.Runtime.InteropServices.COMException)
        {
            SetStatus("シートを切り替えられませんでした。");
        }
    }

    private void CloseViewer(object? sender, EventArgs e)
    {
        closing = true;
        viewer.Dispose();
    }

    private async void Open_Click(object sender, RoutedEventArgs e)
    {
        var dialog = new OpenFileDialog { Filter = "Excel ブック (*.xlsx)|*.xlsx", Multiselect = false };
        if (dialog.ShowDialog(this) == true)
        {
            await ShowWorkbookAsync(dialog.FileName);
        }
    }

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
            await SaveReportAsync(dialog.FileName, workbook, reportOptions);
    }

    private async Task SaveReportAsync(string path, Domain.Workbooks.WorkbookSnapshot workbook, WorkbookReportOptions options)
    {
        state.IsBusy = true;
        SetStatus("HTMLを出力中…");
        try
        {
            await exportReport.ExecuteAsync(path, workbook, options);
            SetStatus("HTMLを保存しました: " + Path.GetFileName(path));
        }
        catch (Exception ex) when (ex is IOException or UnauthorizedAccessException or ArgumentException or NotSupportedException)
        {
            SetStatus("HTMLを保存できませんでした: " + ex.Message);
        }
        finally
        {
            state.IsBusy = false;
        }
    }

    private async void Sample_Click(object sender, RoutedEventArgs e) =>
        await ShowWorkbookAsync(() => openWorkbook.ExecuteAsync(
            () => typeof(MainWindow).Assembly.GetManifestResourceStream("CellTrace.Samples.SalesSample.xlsx")
                ?? throw new FileNotFoundException("同梱サンプルが見つかりません。"),
            SampleFileName), SampleFileName);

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
        {
            return;
        }

        if (FindDroppedWorkbook(e.Data) is string path)
        {
            await ShowWorkbookAsync(path);
        }
        else
        {
            SetStatus(".xlsx ファイルを1つ選んでください。");
        }
    }

    private static string? FindDroppedWorkbook(IDataObject data) =>
        data.GetDataPresent(DataFormats.FileDrop) && data.GetData(DataFormats.FileDrop) is string[] { Length: 1 } paths
        && string.Equals(Path.GetExtension(paths[0]), ".xlsx", StringComparison.OrdinalIgnoreCase) ? paths[0] : null;

    private async void OnWorkbookDropped(string path) => await ShowWorkbookAsync(path);

    private Task ShowWorkbookAsync(string path) =>
        ShowWorkbookAsync(() => openWorkbook.ExecuteAsync(path), Path.GetFileName(path));

    private async Task ShowWorkbookAsync(Func<Task<WorkbookSnapshot>> load, string fileName)
    {
        if (!state.CanOpenWorkbook || closing)
        {
            return;
        }

        state.IsBusy = true;
        state.LoadError = null;
        SetWorkbookLoadProgress(new(fileName));
        try
        {
            var workbook = await load();
            if (!closing)
            {
                await viewer.ShowWorkbookAsync(workbook, (loaded, total) =>
                    SetWorkbookLoadProgress(new(workbook.FileName, loaded, total)));
                state.Workbook = workbook;
                DropCueText.Text = "ここに .xlsx をドロップして切り替え";
                SetStatus("読み取り専用");
            }
        }
        catch (Exception ex)
        {
            if (!closing)
            {
                var error = new WorkbookLoadError(fileName, ex.Message, state.Workbook?.FileName);
                state.LoadError = error;
                SetStatus(error.Status);
            }
        }
        finally
        {
            state.LoadingWorkbook = null;
            state.IsBusy = false;
        }
    }

    private void DismissLoadError_Click(object sender, RoutedEventArgs e)
    {
        if (state.LoadError is not { } error)
            return;

        state.LoadError = null;
        if (state.Status == error.Status)
            SetStatus(state.Workbook is null ? "" : "読み取り専用");
    }

    private void SetWorkbookLoadProgress(WorkbookLoadProgress progress)
    {
        if (closing)
            return;

        state.LoadingWorkbook = progress;
        SetStatus(progress.Status);
    }

    private void SetStatus(string message)
    {
        if (!closing)
        {
            state.Status = message;
        }
    }
}
