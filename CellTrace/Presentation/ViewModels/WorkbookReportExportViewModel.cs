using System.IO;
using CellTrace.Application.Desktop;
using CellTrace.Application.Viewer;
using CellTrace.Application.Workbooks;
using CellTrace.Domain.Workbooks;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;

namespace CellTrace.Presentation.ViewModels;

internal interface IWorkbookReportExportHost
{
    bool CanExport { get; }
    WorkbookSnapshot? Workbook { get; }
    void SetStatus(string message);

    /// <summary>The cell selected on screen, which the report may open on; none when it cannot be told.</summary>
    Task<ReportStartCell?> SelectedCellAsync();
}

/// <summary>Handles the report export dialog flow and reports the result of saving a workbook.</summary>
internal sealed partial class WorkbookReportExportViewModel : ObservableObject
{
    private readonly ExportWorkbookReport _exportReport;
    private readonly IErrorLog _log;
    private readonly IWorkbookDialogs? _dialogs;
    private readonly IWorkbookReportExportHost _host;

    public WorkbookReportExportViewModel(ExportWorkbookReport exportReport, IErrorLog log, IWorkbookDialogs? dialogs,
        IWorkbookReportExportHost host)
    {
        _exportReport = exportReport;
        _log = log;
        _dialogs = dialogs;
        _host = host;
    }

    public bool CanExport => _host.CanExport;

    [ObservableProperty]
    [NotifyCanExecuteChangedFor(nameof(ExportCommand))]
    public partial bool IsBusy { get; private set; }

    [RelayCommand(CanExecute = nameof(CanExport))]
    private async Task ExportAsync()
    {
        if (!CanExport || _dialogs is null || _host.Workbook is not { } source)
            return;

        if (_dialogs.AskReportOptions(source, await _host.SelectedCellAsync()) is not { } options)
            return;
        var suggested = Path.GetFileNameWithoutExtension(source.FileName) + "-CellTrace-Viewer.html";
        if (_dialogs.PickReportPath(suggested) is { } path)
            await ExportAsync(path, options, source);
    }

    internal async Task ExportAsync(string path, WorkbookReportOptions options, WorkbookSnapshot source)
    {
        if (!CanExport)
            return;

        IsBusy = true;
        _host.SetStatus("HTMLを出力中…");
        try
        {
            await _exportReport.ExecuteAsync(path, source, options);
            _host.SetStatus("HTMLを保存しました: " + Path.GetFileName(path));
        }
        catch (Exception ex)
        {
            if (ex is not (IOException or UnauthorizedAccessException))
                _log.Write("HTMLの出力", ex);
            _host.SetStatus("HTMLを保存できませんでした: " + ex.Message);
        }
        finally
        {
            IsBusy = false;
        }
    }

    internal void NotifyCanExecuteChanged() => ExportCommand.NotifyCanExecuteChanged();
}
