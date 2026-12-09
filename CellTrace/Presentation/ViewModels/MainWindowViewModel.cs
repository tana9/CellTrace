using System.IO;
using CellTrace.Application.Desktop;
using CellTrace.Application.Workbooks;
using CellTrace.Domain.Workbooks;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;

namespace CellTrace.Presentation.ViewModels;

/// <summary>
/// The main window's state and workflows: opening, reloading, cancelling and exporting a workbook.
/// The window binds to it and forwards user input here; dialogs go through <see cref="IWorkbookDialogs"/>.
/// </summary>
internal sealed partial class MainWindowViewModel : ObservableObject, IFileDropTarget
{
    internal const string SampleFileName = "SalesSample.xlsx";
    private const string ReadOnlyStatus = "読み取り専用";

    private readonly OpenWorkbook _openWorkbook;
    private readonly ExportWorkbookReport _exportReport;
    private readonly IRecentWorkbooks _recent;
    private readonly IErrorLog _log;
    private readonly WorkbookChangeTracker _changes;
    private readonly IWorkbookDialogs? _dialogs;
    private IWorkbookView? _view;
    private CancellationTokenSource? _loading;
    private string? _pendingPath;
    private string? _queuedPath;
    private bool _closed;

    /// <param name="fileWatcher">Reports saves of the shown workbook; it must report on the UI thread.</param>
    /// <param name="dialogs">Asks the user for files and report options; without it the dialog commands do nothing.</param>
    public MainWindowViewModel(OpenWorkbook openWorkbook, ExportWorkbookReport exportReport,
        IRecentWorkbooks recent, IWorkbookFileWatcher fileWatcher, IErrorLog log,
        IWorkbookDialogs? dialogs = null)
    {
        _openWorkbook = openWorkbook;
        _exportReport = exportReport;
        _recent = recent;
        _log = log;
        _changes = new WorkbookChangeTracker(fileWatcher.Watch, NotifyWorkbookFileChanged);
        _dialogs = dialogs;
        RecentWorkbooks = _recent.Load();
        Status = "初期化中…";
    }

    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(WorkbookName), nameof(WindowTitle), nameof(DropCueText), nameof(CanExportReport))]
    [NotifyCanExecuteChangedFor(nameof(ExportCommand))]
    public partial WorkbookSnapshot? Workbook { get; private set; }

    /// <summary>The full path of the shown workbook; null for the bundled sample.</summary>
    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(CanReload))]
    [NotifyCanExecuteChangedFor(nameof(ReloadCommand))]
    public partial string? WorkbookPath { get; private set; }

    public string WorkbookName => Workbook?.FileName ?? "ブック未選択";
    public string WindowTitle => Workbook is null
        ? $"CellTrace {AppInfo.Version} | Excel 参照ビュー"
        : $"{Workbook.FileName} - CellTrace {AppInfo.Version}";
    public string DropCueText => Workbook is null ? "ここに Excel ブックをドロップ" : "ここに Excel ブックをドロップして切り替え";

    [ObservableProperty]
    public partial string Status { get; private set; }

    /// <summary>True when the shown workbook's file was saved again after it was read.</summary>
    [ObservableProperty]
    public partial bool IsWorkbookOutdated { get; private set; }

    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(RecentWorkbookEntries), nameof(HasRecentWorkbooks))]
    public partial IReadOnlyList<string> RecentWorkbooks { get; private set; }

    public IReadOnlyList<RecentWorkbookEntry> RecentWorkbookEntries =>
        [.. RecentWorkbooks.Select(path => new RecentWorkbookEntry(path))];

    public bool HasRecentWorkbooks => RecentWorkbooks.Count > 0;

    /// <summary>True while files that can be opened are dragged over the window.</summary>
    [ObservableProperty]
    public partial bool IsDropCueVisible { get; private set; }

    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(IsLoadingWorkbook))]
    [NotifyCanExecuteChangedFor(nameof(CancelLoadingCommand))]
    public partial WorkbookLoadProgress? LoadingWorkbook { get; private set; }

    public bool IsLoadingWorkbook => LoadingWorkbook is not null;

    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(HasLoadError))]
    public partial WorkbookLoadError? LoadError { get; private set; }

    public bool HasLoadError => LoadError is not null;

    [ObservableProperty]
    public partial bool IsReady { get; private set; }

    [ObservableProperty]
    public partial bool IsBusy { get; private set; }

    public bool CanOpenWorkbook => IsReady && !IsBusy;
    public bool CanExportReport => CanOpenWorkbook && Workbook is not null;
    public bool CanReload => CanOpenWorkbook && WorkbookPath is not null;

    /// <summary>Connects the initialized workbook view, enables the workbook actions and opens a waiting workbook.</summary>
    public async Task AttachViewAsync(IWorkbookView workbookView)
    {
        _view = workbookView;
        IsReady = true;
        SetStatus("");
        if (_pendingPath is { } path)
        {
            _pendingPath = null;
            await OpenAsync(path);
        }
    }

    public void ReportViewUnavailable(string message) => SetStatus(message);

    /// <summary>The workbook view could not start for an unexpected reason: records it and explains it.</summary>
    public void ReportViewFailed(Exception error)
    {
        _log.Write("画面の初期化", error);
        SetStatus($"画面を初期化できません: {error.Message}");
    }

    public void ReportInvalidDrop() => SetStatus($"Excel ブック（{WorkbookFormats.Names}）を1つ選んでください。");

    /// <summary>Files are dragged over the window: shows the drop cue and returns whether they can be dropped.</summary>
    /// <param name="paths">The dragged files, or null when the drag carries none.</param>
    public bool PreviewDrop(IReadOnlyList<string>? paths) =>
        IsDropCueVisible = CanOpenWorkbook && DroppedWorkbook(paths) is not null;

    public void CancelDrop() => IsDropCueVisible = false;

    /// <summary>Opens a dropped workbook, or explains that only one supported workbook can be dropped.</summary>
    public Task DropAsync(IReadOnlyList<string>? paths)
    {
        IsDropCueVisible = false;
        if (!CanOpenWorkbook)
            return Task.CompletedTask;
        if (DroppedWorkbook(paths) is { } path)
            return OpenAsync(path);
        ReportInvalidDrop();
        return Task.CompletedTask;
    }

    private static string? DroppedWorkbook(IReadOnlyList<string>? paths) =>
        paths is [var path] && WorkbookFormats.IsSupported(path) ? path : null;

    /// <summary>Opens a workbook file. Before the view is ready, the latest request waits and opens once it is.</summary>
    public Task OpenAsync(string path)
    {
        if (_closed)
            return Task.CompletedTask;
        if (_view is null)
        {
            _pendingPath = path;
            return Task.CompletedTask;
        }
        if (_loading is not null)
        {
            // A newer request wins: stop the current load and open this one as soon as it has stopped.
            _queuedPath = path;
            _loading.Cancel();
            return Task.CompletedTask;
        }
        if (IsBusy)
        {
            SetStatus($"HTMLの出力中のため {Path.GetFileName(path)} を開けませんでした。終わってからもう一度開いてください。");
            return Task.CompletedTask;
        }

        var fullPath = Path.GetFullPath(path);
        return LoadAsync(cancel => _openWorkbook.ExecuteAsync(fullPath, cancel), Path.GetFileName(fullPath), fullPath);
    }

    [RelayCommand(CanExecute = nameof(CanOpenWorkbook))]
    public Task OpenSampleAsync() =>
        LoadAsync(cancel => _openWorkbook.ExecuteAsync(OpenBundledSample, SampleFileName, cancel), SampleFileName, null);

    [RelayCommand]
    public void ClearRecentWorkbooks() => RecentWorkbooks = _recent.Clear();

    [RelayCommand]
    private async Task PreviousSheetAsync() => await SwitchSheetAsync(-1);

    [RelayCommand]
    private async Task NextSheetAsync() => await SwitchSheetAsync(1);

    public async Task<bool> SwitchSheetAsync(int step)
    {
        if (!CanOpenWorkbook || _closed || _view is null || Workbook is null)
            return false;

        try
        {
            return await _view.SwitchSheetAsync(step);
        }
        catch (Exception ex) when (ex is InvalidOperationException or System.Runtime.InteropServices.COMException)
        {
            SetStatus("シートを切り替えられませんでした。");
            return false;
        }
    }

    public async Task ExportAsync(string path, WorkbookReportOptions options)
    {
        if (!CanExportReport || _closed || Workbook is not { } source)
            return;

        IsBusy = true;
        SetStatus("HTMLを出力中…");
        try
        {
            await _exportReport.ExecuteAsync(path, source, options);
            SetStatus("HTMLを保存しました: " + Path.GetFileName(path));
        }
        catch (Exception ex)
        {
            if (ex is not (IOException or UnauthorizedAccessException))
                _log.Write("HTMLの出力", ex);
            SetStatus("HTMLを保存できませんでした: " + ex.Message);
        }
        finally
        {
            IsBusy = false;
        }
    }

    /// <summary>Called (on the UI thread) when the shown workbook's file changes on disk.</summary>
    public void NotifyWorkbookFileChanged()
    {
        if (!_closed && WorkbookPath is not null)
            IsWorkbookOutdated = true;
    }

    /// <summary>Stops all status updates; called when the window closes.</summary>
    [RelayCommand]
    public void Close()
    {
        _closed = true;
        _loading?.Cancel();
        _changes.Dispose();
    }

    [RelayCommand(CanExecute = nameof(CanReload))]
    private Task ReloadAsync() => WorkbookPath is { } path ? OpenAsync(path) : Task.CompletedTask;

    /// <summary>Asks for a workbook, starting in the shown workbook's folder, and opens it.</summary>
    [RelayCommand(CanExecute = nameof(CanOpenWorkbook))]
    private Task OpenAsync()
    {
        if (!CanOpenWorkbook || _closed || _dialogs is null)
            return Task.CompletedTask;

        var folder = WorkbookPath is { } current ? Path.GetDirectoryName(current) : null;
        return _dialogs.PickWorkbook(folder) is { } path ? OpenAsync(path) : Task.CompletedTask;
    }

    [RelayCommand(CanExecute = nameof(CanOpenWorkbook))]
    private Task OpenRecentAsync(string path) => OpenAsync(path);

    /// <summary>Asks for the report options and then the file to save, and exports the shown workbook.</summary>
    [RelayCommand(CanExecute = nameof(CanExportReport))]
    private async Task ExportAsync()
    {
        if (!CanExportReport || _closed || _dialogs is null || Workbook is not { } source)
            return;

        if (_dialogs.AskReportOptions(source) is not { } options)
            return;
        var suggested = Path.GetFileNameWithoutExtension(source.FileName) + "-CellTrace-Viewer.html";
        if (_dialogs.PickReportPath(suggested) is { } path)
            await ExportAsync(path, options);
    }

    private async Task LoadAsync(Func<CancellationToken, Task<WorkbookSnapshot>> load, string fileName, string? path)
    {
        if (!CanOpenWorkbook || _closed || _view is null)
            return;

        using var cancel = new CancellationTokenSource();
        _loading = cancel;
        IsBusy = true;
        LoadError = null;
        SetLoadProgress(new(fileName));
        WorkbookChangeTracker.Candidate? nextWatch = null;
        try
        {
            // Watch before reading, while preserving the previous workbook's watcher in case this load fails.
            if (path is not null)
                nextWatch = _changes.Watch(path);

            // Parsing cannot always stop mid-way; WaitAsync lets Cancel return to the previous workbook at once.
            var next = await load(cancel.Token).WaitAsync(cancel.Token);
            var sameFile = path is not null && string.Equals(path, WorkbookPath, StringComparison.OrdinalIgnoreCase);
            await _view.ShowWorkbookAsync(next, (loaded, total) => SetLoadProgress(new(next.FileName, loaded, total)),
                sameFile, cancel.Token);
            if (_closed)
                return;
            Workbook = next;
            WorkbookPath = path;
            IsWorkbookOutdated = _changes.Show(nextWatch);
            nextWatch = null;
            if (path is not null)
                RecentWorkbooks = _recent.Add(path);
            SetStatus(ReadOnlyStatus);
        }
        catch (OperationCanceledException) when (cancel.IsCancellationRequested)
        {
            SetStatus(Workbook is null ? "読み込みを中止しました。" : "読み込みを中止しました。前のブックを表示しています。");
        }
        catch (Exception ex)
        {
            if (_closed)
                return;
            if (WorkbookLoadError.IsUnexpected(ex))
                _log.Write("ブックの読み込み: " + fileName, ex);
            if (path is not null && ex is FileNotFoundException or DirectoryNotFoundException)
                RecentWorkbooks = _recent.Remove(path);
            LoadError = WorkbookLoadError.FromException(fileName, ex, Workbook?.FileName);
            SetStatus(LoadError.Status);
        }
        finally
        {
            nextWatch?.Dispose();
            _loading = null;
            LoadingWorkbook = null;
            IsBusy = false;
        }

        if (_queuedPath is { } requested && !_closed)
        {
            _queuedPath = null;
            await OpenAsync(requested);
        }
    }

    [RelayCommand(CanExecute = nameof(IsLoadingWorkbook))]
    private void CancelLoading() => _loading?.Cancel();

    [RelayCommand]
    private void OpenErrorLog() => FileExplorer.Reveal(_log.Path);

    [RelayCommand]
    private void DismissLoadError()
    {
        if (LoadError is not { } error)
            return;

        LoadError = null;
        if (Status == error.Status)
            SetStatus(Workbook is null ? "" : ReadOnlyStatus);
    }

    private void SetLoadProgress(WorkbookLoadProgress progress)
    {
        if (_closed)
            return;
        LoadingWorkbook = progress;
        SetStatus(progress.Status);
    }

    private void SetStatus(string message)
    {
        if (!_closed)
            Status = message;
    }

    private static Stream OpenBundledSample() =>
        typeof(MainWindowViewModel).Assembly.GetManifestResourceStream("CellTrace.Samples." + SampleFileName)
        ?? throw new FileNotFoundException("同梱サンプルが見つかりません。");

    partial void OnIsReadyChanged(bool value) => NotifyWorkbookActions();

    partial void OnIsBusyChanged(bool value) => NotifyWorkbookActions();

    /// <summary>Readiness and busyness gate every workbook action.</summary>
    private void NotifyWorkbookActions()
    {
        OnPropertyChanged(nameof(CanOpenWorkbook));
        OnPropertyChanged(nameof(CanExportReport));
        OnPropertyChanged(nameof(CanReload));
        OpenCommand.NotifyCanExecuteChanged();
        OpenSampleCommand.NotifyCanExecuteChanged();
        OpenRecentCommand.NotifyCanExecuteChanged();
        ExportCommand.NotifyCanExecuteChanged();
        ReloadCommand.NotifyCanExecuteChanged();
    }
}
