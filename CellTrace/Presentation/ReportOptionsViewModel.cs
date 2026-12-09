using CellTrace.Application.Workbooks;
using CellTrace.Domain.Workbooks;
using CommunityToolkit.Mvvm.ComponentModel;

namespace CellTrace.Presentation;

internal sealed class ReportOptionsViewModel : ObservableObject
{
    private WorkbookReportScope scope;
    private WorkbookReportFormat format;
    private bool includeReview;
    private bool updatingSelection;

    public ReportOptionsViewModel(WorkbookSnapshot workbook)
    {
        Sheets = workbook.Sheets.Select(sheet => new ReportSheetOption(sheet.Name, sheet.IsHidden)).ToArray();
        foreach (var sheet in Sheets)
            sheet.PropertyChanged += (_, _) =>
            {
                if (!updatingSelection)
                    NotifySelection();
            };
    }

    public ReportFormatChoice[] FormatChoices { get; } =
    [
        new(WorkbookReportFormat.Static, "静的レポート"),
        new(WorkbookReportFormat.Interactive, "操作できるHTML（アプリ画面風）")
    ];

    public WorkbookReportFormat Format { get => format; set => SetProperty(ref format, value); }

    public ReportScopeChoice[] ScopeChoices { get; } =
    [
        new(WorkbookReportScope.VisibleSheets, "非表示シートを除く（推奨）"),
        new(WorkbookReportScope.AllSheets, "全シート（非表示も含む）"),
        new(WorkbookReportScope.SelectedSheets, "シートを選ぶ")
    ];

    public ReportSheetOption[] Sheets { get; }

    public WorkbookReportScope Scope
    {
        get => scope;
        set
        {
            if (!SetProperty(ref scope, value))
                return;
            OnPropertyChanged(nameof(IsCustomScope));
            NotifySelection();
        }
    }

    public bool IncludeReview { get => includeReview; set => SetProperty(ref includeReview, value); }
    public bool IsCustomScope => Scope == WorkbookReportScope.SelectedSheets;
    public bool CanContinue => IncludedSheets.Any();
    public string SelectionSummary => $"出力するシート：{IncludedSheets.Count()} / {Sheets.Length}";

    public WorkbookReportOptions BuildOptions() => new(Scope, IncludeReview,
        IsCustomScope ? IncludedSheets.Select(sheet => sheet.Name).ToArray() : null, Format);

    public void SelectAllSheets() => UpdateSheetSelection(_ => true);

    public void SelectVisibleSheets() => UpdateSheetSelection(sheet => !sheet.IsHidden);

    public void ClearSheetSelection() => UpdateSheetSelection(_ => false);

    private void UpdateSheetSelection(Func<ReportSheetOption, bool> select)
    {
        updatingSelection = true;
        try
        {
            foreach (var sheet in Sheets)
                sheet.IsSelected = select(sheet);
        }
        finally
        {
            updatingSelection = false;
            NotifySelection();
        }
    }

    private IEnumerable<ReportSheetOption> IncludedSheets => Scope switch
    {
        WorkbookReportScope.AllSheets => Sheets,
        WorkbookReportScope.SelectedSheets => Sheets.Where(sheet => sheet.IsSelected),
        _ => Sheets.Where(sheet => !sheet.IsHidden)
    };

    private void NotifySelection()
    {
        OnPropertyChanged(nameof(CanContinue));
        OnPropertyChanged(nameof(SelectionSummary));
    }
}

internal sealed record ReportFormatChoice(WorkbookReportFormat Value, string Label);

internal sealed record ReportScopeChoice(WorkbookReportScope Value, string Label);

internal sealed class ReportSheetOption(string name, bool hidden) : ObservableObject
{
    private bool selected;
    public string Name { get; } = name;
    public bool IsHidden { get; } = hidden;
    public string Label => IsHidden ? Name + "（非表示）" : Name;
    public bool IsSelected { get => selected; set => SetProperty(ref selected, value); }
}
