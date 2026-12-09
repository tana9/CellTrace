using CellTrace.Domain.Workbooks;
using CommunityToolkit.Mvvm.ComponentModel;

namespace CellTrace.Presentation;

internal sealed class MainWindowViewModel : ObservableObject
{
    private string status = "初期化中…";
    private string workbookName = "ブック未選択";

    private bool isReady;
    private bool isBusy;
    private WorkbookSnapshot? workbook;
    private WorkbookLoadProgress? loadingWorkbook;
    private WorkbookLoadError? loadError;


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
        }
    }
    public string Status { get => status; set => SetProperty(ref status, value); }

    public WorkbookLoadProgress? LoadingWorkbook
    {
        get => loadingWorkbook;
        set
        {
            var wasLoading = IsLoadingWorkbook;
            if (SetProperty(ref loadingWorkbook, value) && wasLoading != IsLoadingWorkbook)
                OnPropertyChanged(nameof(IsLoadingWorkbook));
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

    private void NotifyWorkbookActions()
    {
        OnPropertyChanged(nameof(CanOpenWorkbook));
        OnPropertyChanged(nameof(CanExportReport));
    }
}
