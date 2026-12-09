using CellTrace.Application.Workbooks;
using CellTrace.Domain.Workbooks;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;

namespace CellTrace.Presentation.ViewModels;

internal sealed partial class ReportOptionsViewModel : ObservableObject
{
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

    public ReportScopeChoice[] ScopeChoices { get; } =
    [
        new(WorkbookReportScope.VisibleSheets, "非表示シートを除く（推奨）"),
        new(WorkbookReportScope.AllSheets, "全シート（非表示も含む）"),
        new(WorkbookReportScope.SelectedSheets, "シートを選ぶ")
    ];

    public ReportSheetOption[] Sheets { get; }

    [ObservableProperty]
    [NotifyPropertyChangedFor(nameof(IsCustomScope), nameof(CanContinue), nameof(SelectionSummary))]
    public partial WorkbookReportScope Scope { get; set; }

    [ObservableProperty]
    public partial bool IncludeReview { get; set; }

    public bool IsCustomScope => Scope == WorkbookReportScope.SelectedSheets;
    public bool CanContinue => IncludedSheets.Any();
    public string SelectionSummary => $"出力するシート：{IncludedSheets.Count()} / {Sheets.Length}";

    public WorkbookReportOptions BuildOptions() => new(Scope, IncludeReview,
        IsCustomScope ? IncludedSheets.Select(sheet => sheet.Name).ToArray() : null);

    [RelayCommand]
    public void SelectAllSheets() => UpdateSheetSelection(_ => true);

    [RelayCommand]
    public void SelectVisibleSheets() => UpdateSheetSelection(sheet => !sheet.IsHidden);

    [RelayCommand]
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

internal sealed record ReportScopeChoice(WorkbookReportScope Value, string Label);

internal sealed partial class ReportSheetOption(string name, bool hidden) : ObservableObject
{
    public string Name { get; } = name;
    public bool IsHidden { get; } = hidden;
    public string Label => IsHidden ? Name + "（非表示）" : Name;

    [ObservableProperty]
    public partial bool IsSelected { get; set; }
}
