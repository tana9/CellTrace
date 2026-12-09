using System.IO;
using CellTrace.Application.Workbooks;
using CellTrace.Domain.Workbooks;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;

namespace CellTrace.Presentation;

/// <summary>
/// The main window's state and workflows: opening, cancelling and exporting a workbook.
/// The window only shows dialogs and forwards user input here.
/// </summary>
internal sealed class MainWindowViewModel : ObservableObject
{
    internal const string SampleFileName = "SalesSample.xlsx";
    private const string ReadOnlyStatus = "読み取り専用";

    private readonly OpenWorkbook openWorkbook;
    private readonly ExportWorkbookReport exportReport;
    private IWorkbookView? view;
    private CancellationTokenSource? loading;
    private bool closed;

    private string status = "初期化中…";
    private string workbookName = "ブック未選択";
    private bool isReady;
    private bool isBusy;
    private WorkbookSnapshot? workbook;
    private WorkbookLoadProgress? loadingWorkbook;
    private WorkbookLoadError? loadError;

    public MainWindowViewModel(OpenWorkbook openWorkbook, ExportWorkbookReport exportReport)
    {
        this.openWorkbook = openWorkbook;
        this.exportReport = exportReport;
        CancelLoadingCommand = new RelayCommand(CancelLoading, () => IsLoadingWorkbook);
        DismissLoadErrorCommand = new RelayCommand(DismissLoadError);
    }

    public IRelayCommand CancelLoadingCommand { get; }
    public IRelayCommand DismissLoadErrorCommand { get; }

    public string WorkbookName { get => workbookName; private set => SetProperty(ref workbookName, value); }
    public WorkbookSnapshot? Workbook
    {
        get => workbook;
        set
        {
            if (!SetProperty(ref workbook, value))
                return;

            WorkbookName = value?.FileName ?? "ブック未選択";
            OnPropertyChanged(nameof(CanExportReport));
            OnPropertyChanged(nameof(DropCueText));
        }
    }
    public string DropCueText => Workbook is null ? "ここに Excel ブックをドロップ" : "ここに .xlsx をドロップして切り替え";
    public string Status { get => status; set => SetProperty(ref status, value); }

    public WorkbookLoadProgress? LoadingWorkbook
    {
        get => loadingWorkbook;
        set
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
        set
        {
            if (SetProperty(ref loadError, value))
                OnPropertyChanged(nameof(HasLoadError));
        }
    }

    public bool HasLoadError => LoadError is not null;
    public bool IsReady
    {
        get => isReady;
        set { if (SetProperty(ref isReady, value)) NotifyWorkbookActions(); }
    }
    public bool IsBusy
    {
        get => isBusy;
        set { if (SetProperty(ref isBusy, value)) NotifyWorkbookActions(); }
    }
    public bool CanOpenWorkbook => IsReady && !IsBusy;
    public bool CanExportReport => CanOpenWorkbook && Workbook is not null;

    /// <summary>Connects the initialized workbook view and enables the workbook actions.</summary>
    public void AttachView(IWorkbookView workbookView)
    {
        view = workbookView;
        IsReady = true;
        SetStatus("");
    }

    public void ReportViewUnavailable(string message) => SetStatus(message);

    public void ReportInvalidDrop() => SetStatus(".xlsx ファイルを1つ選んでください。");

    public Task OpenAsync(string path) =>
        LoadAsync(cancel => openWorkbook.ExecuteAsync(path, cancel), Path.GetFileName(path));

    public Task OpenSampleAsync() =>
        LoadAsync(cancel => openWorkbook.ExecuteAsync(OpenBundledSample, SampleFileName, cancel), SampleFileName);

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
            SetStatus("HTMLを保存できませんでした: " + ex.Message);
        }
        finally
        {
            IsBusy = false;
        }
    }

    /// <summary>Stops all status updates; called when the window closes.</summary>
    public void Close()
    {
        closed = true;
        loading?.Cancel();
    }

    private async Task LoadAsync(Func<CancellationToken, Task<WorkbookSnapshot>> load, string fileName)
    {
        if (!CanOpenWorkbook || closed || view is null)
            return;

        using var cancel = new CancellationTokenSource();
        loading = cancel;
        IsBusy = true;
        LoadError = null;
        SetLoadProgress(new(fileName));
        try
        {
            // Parsing cannot always stop mid-way; WaitAsync lets Cancel return to the previous workbook at once.
            var next = await load(cancel.Token).WaitAsync(cancel.Token);
            await view.ShowWorkbookAsync(next, (loaded, total) => SetLoadProgress(new(next.FileName, loaded, total)),
                cancel.Token);
            if (closed)
                return;
            Workbook = next;
            SetStatus(ReadOnlyStatus);
        }
        catch (OperationCanceledException) when (cancel.IsCancellationRequested)
        {
            SetStatus(Workbook is null ? "読み込みを中止しました。" : "読み込みを中止しました。前のブックを表示しています。");
        }
        catch (Exception ex)
        {
            if (!closed)
            {
                LoadError = WorkbookLoadError.FromException(fileName, ex, Workbook?.FileName);
                SetStatus(LoadError.Status);
            }
        }
        finally
        {
            loading = null;
            LoadingWorkbook = null;
            IsBusy = false;
        }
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
    }
}
