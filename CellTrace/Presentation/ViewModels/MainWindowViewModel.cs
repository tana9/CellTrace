using System.IO;
using CellTrace.Application.Desktop;
using CellTrace.Application.Viewer;
using CellTrace.Application.Workbooks;
using CellTrace.Domain.Workbooks;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;

namespace CellTrace.Presentation.ViewModels;

/// <summary>
/// The main window's state and workflows: opening, reloading and cancelling a workbook.
/// The window binds to it and forwards user input here; dialogs go through <see cref="IWorkbookDialogs"/>.
/// </summary>
internal sealed partial class MainWindowViewModel : ObservableObject, IWorkbookReportExportHost
{
    private const string ReadOnlyStatus = "読み取り専用 · 再計算なし";

    private readonly OpenWorkbook _openWorkbook;
    private readonly IErrorLog _log;
    private readonly IFileExplorer _explorer;
    private readonly ISampleWorkbook _sample;
    private readonly WorkbookChangeTracker _changes;
    private readonly IWorkbookDialogs? _dialogs;
    private IWorkbookView? _view;
    private CancellationTokenSource? _loading;
    private string? _pendingPath;
    private string? _queuedPath;
    private bool _closed;

    /// <param name="fileWatcher">Reports saves of the shown workbook; it must report on the UI thread.</param>
    /// <param name="dialogs">Handles workbook selection and is shared with the report export workflow.</param>
    public MainWindowViewModel(OpenWorkbook openWorkbook, ExportWorkbookReport exportReport,
        IRecentWorkbooks recent, IWorkbookFileWatcher fileWatcher, IErrorLog log, IFileExplorer explorer,
        ISampleWorkbook sample, IWorkbookDialogs? dialogs = null)
    {
        _openWorkbook = openWorkbook;
        Recent = new RecentWorkbooksViewModel(recent);
        Drop = new WorkbookDropViewModel(() => CanOpenWorkbook, path => OpenAsync(path), SetStatus);
        _log = log;
        _explorer = explorer;
        _sample = sample;
        _changes = new WorkbookChangeTracker(fileWatcher, NotifyWorkbookFileChanged);
        _dialogs = dialogs;
        ReportExport = new WorkbookReportExportViewModel(exportReport, log, dialogs, this);
        ReportExport.PropertyChanged += (_, args) =>
        {
            if (args.PropertyName == nameof(WorkbookReportExportViewModel.IsBusy))
            {
                OnPropertyChanged(nameof(IsBusy));
                NotifyWorkbookActions();
            }
        };
        Status = "初期化中…";
    }

    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(WorkbookName), nameof(WindowTitle), nameof(CanExportReport))]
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

    [ObservableProperty]
    public partial string Status { get; private set; }

    /// <summary>True when the shown workbook's file was saved again after it was read.</summary>
    [ObservableProperty]
    public partial bool IsWorkbookOutdated { get; private set; }

    public RecentWorkbooksViewModel Recent { get; }

    public WorkbookReportExportViewModel ReportExport { get; }

    /// <summary>Files dragged onto the window.</summary>
    public WorkbookDropViewModel Drop { get; }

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

    public bool IsBusy => _loading is not null || ReportExport.IsBusy;

    public bool CanOpenWorkbook => IsReady && !IsBusy;
    public bool CanExportReport => CanOpenWorkbook && Workbook is not null;
    public bool CanReload => CanOpenWorkbook && WorkbookPath is not null;

    bool IWorkbookReportExportHost.CanExport => CanExportReport && !_closed;
    WorkbookSnapshot? IWorkbookReportExportHost.Workbook => Workbook;
    void IWorkbookReportExportHost.SetStatus(string message) => SetStatus(message);

    async Task<ReportStartCell?> IWorkbookReportExportHost.SelectedCellAsync()
    {
        if (_view is null)
            return null;
        try
        {
            return await _view.SelectedCellAsync();
        }
        catch (Exception ex) when (ex is InvalidOperationException or System.Text.Json.JsonException
            or System.Runtime.InteropServices.COMException)
        {
            // Without the page's answer the report opens on its first sheet, as it did before.
            return null;
        }
    }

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
            // Cancel() would finish the current load right here and start this request before a request made just
            // after it is seen; CancelAsync lets the load finish later on the UI thread, so the newest request wins.
            _ = _loading.CancelAsync();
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
        LoadAsync(cancel => _openWorkbook.ExecuteAsync(_sample.Open, _sample.FileName, cancel), _sample.FileName, null);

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

    public Task ExportAsync(string path, WorkbookReportOptions options) =>
        Workbook is { } source ? ReportExport.ExportAsync(path, options, source) : Task.CompletedTask;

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

    private async Task LoadAsync(Func<CancellationToken, Task<WorkbookSnapshot>> load, string fileName, string? path)
    {
        if (!CanOpenWorkbook || _closed || _view is null)
            return;

        await LoadOnceAsync(_view, load, fileName, path);
        await OpenQueuedAsync();
    }

    /// <summary>Reads and shows one workbook; on failure or cancel the previous one stays.</summary>
    private async Task LoadOnceAsync(IWorkbookView view, Func<CancellationToken, Task<WorkbookSnapshot>> load,
        string fileName, string? path)
    {
        using var cancel = new CancellationTokenSource();
        BeginLoading(cancel, fileName);
        WorkbookChangeTracker.Candidate? nextWatch = null;
        try
        {
            // Watch before reading, while preserving the previous workbook's watcher in case this load fails.
            if (path is not null)
                nextWatch = _changes.Watch(path);

            // Parsing cannot always stop mid-way; WaitAsync lets Cancel return to the previous workbook at once.
            var next = await load(cancel.Token).WaitAsync(cancel.Token);
            var sameFile = path is not null && string.Equals(path, WorkbookPath, StringComparison.OrdinalIgnoreCase);
            await view.ShowWorkbookAsync(next, (loaded, total) => SetLoadProgress(new(next.FileName, loaded, total)),
                sameFile, cancel.Token);
            if (_closed)
                return;
            CompleteLoad(next, path, nextWatch);
            nextWatch = null;
        }
        catch (OperationCanceledException) when (cancel.IsCancellationRequested)
        {
            SetStatus(Workbook is null ? "読み込みを中止しました。" : "読み込みを中止しました。前のブックを表示しています。");
        }
        catch (Exception ex)
        {
            if (_closed)
                return;
            ReportLoadFailure(fileName, path, ex);
        }
        finally
        {
            nextWatch?.Dispose();
            EndLoading();
        }
    }

    private void BeginLoading(CancellationTokenSource cancel, string fileName)
    {
        _loading = cancel;
        OnPropertyChanged(nameof(IsBusy));
        NotifyWorkbookActions();
        LoadError = null;
        SetLoadProgress(new(fileName));
    }

    private void EndLoading()
    {
        _loading = null;
        LoadingWorkbook = null;
        OnPropertyChanged(nameof(IsBusy));
        NotifyWorkbookActions();
    }

    /// <summary>Opens the newest workbook requested while the last load was running.</summary>
    private Task OpenQueuedAsync()
    {
        if (_queuedPath is not { } requested || _closed)
            return Task.CompletedTask;
        _queuedPath = null;
        return OpenAsync(requested);
    }

    /// <summary>The workbook is on screen: makes it the shown one, with its file's watch and a place in the recent list.</summary>
    private void CompleteLoad(WorkbookSnapshot workbook, string? path, WorkbookChangeTracker.Candidate? watch)
    {
        Workbook = workbook;
        WorkbookPath = path;
        IsWorkbookOutdated = _changes.Show(watch);
        if (path is not null)
            Recent.Add(path);
        SetStatus(ReadOnlyStatus);
    }

    /// <summary>Explains a failed load; the shown workbook stays. Only unexpected failures are logged.</summary>
    private void ReportLoadFailure(string fileName, string? path, Exception error)
    {
        if (WorkbookLoadError.IsUnexpected(error))
            _log.Write("ブックの読み込み: " + fileName, error);
        if (path is not null && error is FileNotFoundException or DirectoryNotFoundException)
            Recent.Remove(path);
        LoadError = WorkbookLoadError.FromException(fileName, error, Workbook?.FileName);
        SetStatus(LoadError.Status);
    }

    [RelayCommand(CanExecute = nameof(IsLoadingWorkbook))]
    private void CancelLoading() => _loading?.Cancel();

    [RelayCommand]
    private void OpenErrorLog() => _explorer.Reveal(_log.Path);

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

    partial void OnWorkbookChanged(WorkbookSnapshot? value)
    {
        Drop.HasWorkbook = value is not null;
        ReportExport.NotifyCanExecuteChanged();
    }

    partial void OnIsReadyChanged(bool value) => NotifyWorkbookActions();

    /// <summary>Readiness and busyness gate every workbook action.</summary>
    private void NotifyWorkbookActions()
    {
        OnPropertyChanged(nameof(CanOpenWorkbook));
        OnPropertyChanged(nameof(CanExportReport));
        OnPropertyChanged(nameof(CanReload));
        OpenCommand.NotifyCanExecuteChanged();
        OpenSampleCommand.NotifyCanExecuteChanged();
        OpenRecentCommand.NotifyCanExecuteChanged();
        ReportExport.NotifyCanExecuteChanged();
        ReloadCommand.NotifyCanExecuteChanged();
    }
}
