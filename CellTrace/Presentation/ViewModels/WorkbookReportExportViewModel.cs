using System.IO;
using CellTrace.Application.Desktop;
using CellTrace.Application.Workbooks;
using CellTrace.Domain.Workbooks;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;

namespace CellTrace.Presentation.ViewModels;

/// <summary>Handles the report export dialog flow and reports the result of saving a workbook.</summary>
internal sealed partial class WorkbookReportExportViewModel : ObservableObject
{
    private readonly ExportWorkbookReport _exportReport;
    private readonly IErrorLog _log;
    private readonly IWorkbookDialogs? _dialogs;
    private readonly Func<bool> _canExport;
    private readonly Func<WorkbookSnapshot?> _getWorkbook;
    private readonly Action<string> _setStatus;

    public WorkbookReportExportViewModel(ExportWorkbookReport exportReport, IErrorLog log, IWorkbookDialogs? dialogs,
        Func<bool> canExport, Func<WorkbookSnapshot?> getWorkbook, Action<string> setStatus)
    {
        _exportReport = exportReport;
        _log = log;
        _dialogs = dialogs;
        _canExport = canExport;
        _getWorkbook = getWorkbook;
        _setStatus = setStatus;
    }

    public bool CanExport => _canExport();

    [ObservableProperty]
    [NotifyCanExecuteChangedFor(nameof(ExportCommand))]
    public partial bool IsBusy { get; private set; }

    [RelayCommand(CanExecute = nameof(CanExport))]
    private async Task ExportAsync()
    {
        if (!CanExport || _dialogs is null || _getWorkbook() is not { } source)
            return;

        if (_dialogs.AskReportOptions(source) is not { } options)
            return;
        var suggested = Path.GetFileNameWithoutExtension(source.FileName) + "-CellTrace-Viewer.html";
        if (_dialogs.PickReportPath(suggested) is { } path)
            await ExportAsync(path, options, source);
    }

    public async Task ExportAsync(string path, WorkbookReportOptions options, WorkbookSnapshot source)
    {
        if (!CanExport)
            return;

        IsBusy = true;
        _setStatus("HTMLを出力中…");
        try
        {
            await _exportReport.ExecuteAsync(path, source, options);
            _setStatus("HTMLを保存しました: " + Path.GetFileName(path));
        }
        catch (Exception ex)
        {
            if (ex is not (IOException or UnauthorizedAccessException))
                _log.Write("HTMLの出力", ex);
            _setStatus("HTMLを保存できませんでした: " + ex.Message);
        }
        finally
        {
            IsBusy = false;
        }
    }

    internal void NotifyCanExecuteChanged() => ExportCommand.NotifyCanExecuteChanged();
}
