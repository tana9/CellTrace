using System.IO;
using CellTrace.Application.Workbooks;
using CellTrace.Domain.Workbooks;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;

namespace CellTrace.Presentation.ViewModels;

/// <summary>
/// The main window's state and workflows: opening, reloading, cancelling and exporting a workbook.
/// The window only shows dialogs and forwards user input here.
/// </summary>
internal sealed class MainWindowViewModel : ObservableObject
{
    internal const string SampleFileName = "SalesSample.xlsx";
    private const string ReadOnlyStatus = "読み取り専用";

    private readonly OpenWorkbook openWorkbook;
    private readonly ExportWorkbookReport exportReport;
    private readonly RecentWorkbooks recent;
    private readonly Func<string, Action, IDisposable> watchFile;
    private readonly ErrorLog log;
    private IWorkbookView? view;
    private CancellationTokenSource? loading;
    private WorkbookObservation? observation;
    private string? pendingPath;
    private string? queuedPath;
    private bool closed;

    private string status = "初期化中…";
    private bool isReady;
    private bool isBusy;
    private WorkbookSnapshot? workbook;
    private string? workbookPath;
    private bool isWorkbookOutdated;
    private WorkbookLoadProgress? loadingWorkbook;
    private WorkbookLoadError? loadError;
    private IReadOnlyList<string> recentWorkbooks;

    /// <param name="watchFile">Starts watching a workbook file; the callback may run on any thread and is marshalled by the caller.</param>
    public MainWindowViewModel(OpenWorkbook openWorkbook, ExportWorkbookReport exportReport,
        RecentWorkbooks? recent = null, Func<string, Action, IDisposable>? watchFile = null, ErrorLog? log = null)
    {
        this.openWorkbook = openWorkbook;
        this.exportReport = exportReport;
        this.recent = recent ?? Presentation.RecentWorkbooks.Default;
        this.watchFile = watchFile ?? WorkbookFileWatcher.Watch;
        this.log = log ?? ErrorLog.Default;
        recentWorkbooks = this.recent.Load();
        CancelLoadingCommand = new RelayCommand(CancelLoading, () => IsLoadingWorkbook);
        DismissLoadErrorCommand = new RelayCommand(DismissLoadError);
        OpenErrorLogCommand = new RelayCommand(this.log.Reveal);
        ReloadCommand = new AsyncRelayCommand(ReloadAsync, () => CanReload);
    }

    public IRelayCommand CancelLoadingCommand { get; }
    public IRelayCommand DismissLoadErrorCommand { get; }
    public IRelayCommand OpenErrorLogCommand { get; }
    public IAsyncRelayCommand ReloadCommand { get; }

    public WorkbookSnapshot? Workbook
    {
        get => workbook;
        private set
        {
            if (!SetProperty(ref workbook, value))
                return;

            OnPropertyChanged(nameof(WorkbookName));
            OnPropertyChanged(nameof(WindowTitle));
            OnPropertyChanged(nameof(DropCueText));
            NotifyWorkbookActions();
        }
    }

    /// <summary>The full path of the shown workbook; null for the bundled sample.</summary>
    public string? WorkbookPath
    {
        get => workbookPath;
        private set
        {
            if (SetProperty(ref workbookPath, value))
                NotifyWorkbookActions();
        }
    }

    public string WorkbookName => Workbook?.FileName ?? "ブック未選択";
    public string WindowTitle => Workbook is null
        ? $"CellTrace {AppInfo.Version} | Excel 参照ビュー"
        : $"{Workbook.FileName} - CellTrace {AppInfo.Version}";
    public string DropCueText => Workbook is null ? "ここに Excel ブックをドロップ" : "ここに Excel ブックをドロップして切り替え";
    public string Status { get => status; private set => SetProperty(ref status, value); }

    /// <summary>True when the shown workbook's file was saved again after it was read.</summary>
    public bool IsWorkbookOutdated { get => isWorkbookOutdated; private set => SetProperty(ref isWorkbookOutdated, value); }

    public IReadOnlyList<string> RecentWorkbooks { get => recentWorkbooks; private set => SetProperty(ref recentWorkbooks, value); }

    public WorkbookLoadProgress? LoadingWorkbook
    {
        get => loadingWorkbook;
        private set
        {
            var wasLoading = IsLoadingWorkbook;
            if (!SetProperty(ref loadingWorkbook, value) || wasLoading == IsLoadingWorkbook)
                return;
            OnPropertyChanged(nameof(IsLoadingWorkbook));
            CancelLoadingCommand.NotifyCanExecuteChanged();
        }
    }

    public bool IsLoadingWorkbook => LoadingWorkbook is not null;

    public WorkbookLoadError? LoadError
    {
        get => loadError;
        private set
        {
            if (SetProperty(ref loadError, value))
                OnPropertyChanged(nameof(HasLoadError));
        }
    }

    public bool HasLoadError => LoadError is not null;
    public bool IsReady
    {
        get => isReady;
        private set { if (SetProperty(ref isReady, value)) NotifyWorkbookActions(); }
    }
    public bool IsBusy
    {
        get => isBusy;
        private set { if (SetProperty(ref isBusy, value)) NotifyWorkbookActions(); }
    }
    public bool CanOpenWorkbook => IsReady && !IsBusy;
    public bool CanExportReport => CanOpenWorkbook && Workbook is not null;
    public bool CanReload => CanOpenWorkbook && WorkbookPath is not null;

    /// <summary>Connects the initialized workbook view, enables the workbook actions and opens a waiting workbook.</summary>
    public async Task AttachViewAsync(IWorkbookView workbookView)
    {
        view = workbookView;
        IsReady = true;
        SetStatus("");
        if (pendingPath is { } path)
        {
            pendingPath = null;
            await OpenAsync(path);
        }
    }

    public void ReportViewUnavailable(string message) => SetStatus(message);

    public void ReportInvalidDrop() => SetStatus($"Excel ブック（{WorkbookFormats.Names}）を1つ選んでください。");

    /// <summary>Opens a workbook file. Before the view is ready, the latest request waits and opens once it is.</summary>
    public Task OpenAsync(string path)
    {
        if (closed)
            return Task.CompletedTask;
        if (view is null)
        {
            pendingPath = path;
            return Task.CompletedTask;
        }
        if (loading is not null)
        {
            // A newer request wins: stop the current load and open this one as soon as it has stopped.
            queuedPath = path;
            loading.Cancel();
            return Task.CompletedTask;
        }
        if (IsBusy)
        {
            SetStatus($"HTMLの出力中のため {Path.GetFileName(path)} を開けませんでした。終わってからもう一度開いてください。");
            return Task.CompletedTask;
        }

        var fullPath = Path.GetFullPath(path);
        return LoadAsync(cancel => openWorkbook.ExecuteAsync(fullPath, cancel), Path.GetFileName(fullPath), fullPath);
    }

    public Task OpenSampleAsync() =>
        LoadAsync(cancel => openWorkbook.ExecuteAsync(OpenBundledSample, SampleFileName, cancel), SampleFileName, null);

    public void ClearRecentWorkbooks() => RecentWorkbooks = recent.Clear();

    public async Task<bool> SwitchSheetAsync(int step)
    {
        if (!CanOpenWorkbook || closed || view is null || Workbook is null)
            return false;

        try
        {
            return await view.SwitchSheetAsync(step);
        }
        catch (Exception ex) when (ex is InvalidOperationException or System.Runtime.InteropServices.COMException)
        {
            SetStatus("シートを切り替えられませんでした。");
            return false;
        }
    }

    public async Task ExportAsync(string path, WorkbookReportOptions options)
    {
        if (!CanExportReport || closed || Workbook is not { } source)
            return;

        IsBusy = true;
        SetStatus("HTMLを出力中…");
        try
        {
            await exportReport.ExecuteAsync(path, source, options);
            SetStatus("HTMLを保存しました: " + Path.GetFileName(path));
        }
        catch (Exception ex)
        {
            if (ex is not (IOException or UnauthorizedAccessException))
                log.Write("HTMLの出力", ex);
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
        if (!closed && WorkbookPath is not null)
            IsWorkbookOutdated = true;
    }

    /// <summary>Stops all status updates; called when the window closes.</summary>
    public void Close()
    {
        closed = true;
        loading?.Cancel();
        observation?.Dispose();
        observation = null;
    }

    private Task ReloadAsync() => WorkbookPath is { } path ? OpenAsync(path) : Task.CompletedTask;

    private async Task LoadAsync(Func<CancellationToken, Task<WorkbookSnapshot>> load, string fileName, string? path)
    {
        if (!CanOpenWorkbook || closed || view is null)
            return;

        using var cancel = new CancellationTokenSource();
        loading = cancel;
        IsBusy = true;
        LoadError = null;
        SetLoadProgress(new(fileName));
        WorkbookObservation? nextObservation = null;
        try
        {
            // Watch before reading, while preserving the previous workbook's watcher in case this load fails.
            if (path is not null)
                nextObservation = Observe(path);

            // Parsing cannot always stop mid-way; WaitAsync lets Cancel return to the previous workbook at once.
            var next = await load(cancel.Token).WaitAsync(cancel.Token);
            var sameFile = path is not null && string.Equals(path, WorkbookPath, StringComparison.OrdinalIgnoreCase);
            await view.ShowWorkbookAsync(next, (loaded, total) => SetLoadProgress(new(next.FileName, loaded, total)),
                sameFile, cancel.Token);
            if (closed)
                return;
            Workbook = next;
            WorkbookPath = path;
            var previousObservation = observation;
            observation = nextObservation;
            nextObservation = null;
            IsWorkbookOutdated = observation?.Changed == true;
            previousObservation?.Dispose();
            if (path is not null)
                RecentWorkbooks = recent.Add(path);
            SetStatus(ReadOnlyStatus);
        }
        catch (OperationCanceledException) when (cancel.IsCancellationRequested)
        {
            SetStatus(Workbook is null ? "読み込みを中止しました。" : "読み込みを中止しました。前のブックを表示しています。");
        }
        catch (Exception ex)
        {
            if (closed)
                return;
            if (WorkbookLoadError.IsUnexpected(ex))
                log.Write("ブックの読み込み: " + fileName, ex);
            if (path is not null && ex is FileNotFoundException or DirectoryNotFoundException)
                RecentWorkbooks = recent.Remove(path);
            LoadError = WorkbookLoadError.FromException(fileName, ex, Workbook?.FileName);
            SetStatus(LoadError.Status);
        }
        finally
        {
            nextObservation?.Dispose();
            loading = null;
            LoadingWorkbook = null;
            IsBusy = false;
        }

        if (queuedPath is { } requested && !closed)
        {
            queuedPath = null;
            await OpenAsync(requested);
        }
    }

    private WorkbookObservation Observe(string path)
    {
        var candidate = new WorkbookObservation();
        candidate.Watcher = watchFile(path, () =>
        {
            candidate.Changed = true;
            // A notification can already be queued on the dispatcher when its watcher is disposed.
            if (ReferenceEquals(observation, candidate))
                NotifyWorkbookFileChanged();
        });
        return candidate;
    }

    private sealed class WorkbookObservation : IDisposable
    {
        public IDisposable? Watcher { get; set; }
        public bool Changed { get; set; }

        public void Dispose() => Watcher?.Dispose();
    }

    private void CancelLoading() => loading?.Cancel();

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
        if (closed)
            return;
        LoadingWorkbook = progress;
        SetStatus(progress.Status);
    }

    private void SetStatus(string message)
    {
        if (!closed)
            Status = message;
    }

    private static Stream OpenBundledSample() =>
        typeof(MainWindowViewModel).Assembly.GetManifestResourceStream("CellTrace.Samples." + SampleFileName)
        ?? throw new FileNotFoundException("同梱サンプルが見つかりません。");

    private void NotifyWorkbookActions()
    {
        OnPropertyChanged(nameof(CanOpenWorkbook));
        OnPropertyChanged(nameof(CanExportReport));
        OnPropertyChanged(nameof(CanReload));
        ReloadCommand.NotifyCanExecuteChanged();
    }
}
