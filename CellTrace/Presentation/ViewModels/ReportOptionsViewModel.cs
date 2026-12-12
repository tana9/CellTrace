using CellTrace.Application.Viewer;
using CellTrace.Application.Workbooks;
using CellTrace.Domain.Workbooks;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;

namespace CellTrace.Presentation.ViewModels;

internal sealed partial class ReportOptionsViewModel : ObservableObject
{
    private readonly WorkbookSnapshot _workbook;
    private bool _updatingSelection;

    /// <param name="selectedCell">The cell selected on screen, which the report may open on.</param>
    public ReportOptionsViewModel(WorkbookSnapshot workbook, ReportStartCell? selectedCell = null)
    {
        _workbook = workbook;
        SelectedCell = selectedCell;
        OpenAtSelectedCell = selectedCell is not null;
        Sheets = [.. workbook.Sheets.Select(sheet => new ReportSheetOption(sheet.Name, sheet.IsHidden))];
        foreach (var sheet in Sheets)
            sheet.PropertyChanged += (_, _) =>
            {
                if (!_updatingSelection)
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
    [NotifyPropertyChangedFor(nameof(IsCustomScope), nameof(CanContinue), nameof(SelectionSummary), nameof(ContentSummary),
        nameof(OutsideReferenceSummary), nameof(HasOutsideReferences), nameof(CanOpenAtSelectedCell))]
    public partial WorkbookReportScope Scope { get; set; }

    [ObservableProperty]
    public partial bool IncludeReview { get; set; }

    public ReportStartCell? SelectedCell { get; }
    public bool HasSelectedCell => SelectedCell is not null;

    /// <summary>Whether the report opens on the selected cell with its reference tree shown.</summary>
    [ObservableProperty]
    public partial bool OpenAtSelectedCell { get; set; }

    public string SelectedCellLabel => SelectedCell is { } cell
        ? $"選んでいるセル（{cell.Sheet}!{cell.Address}）の参照ツリーを開いた状態で始める"
        : "";

    /// <summary>Whether the selected cell's sheet is among those exported, so the report can open on it.</summary>
    public bool CanOpenAtSelectedCell => SelectedCell is { } cell
        && IncludedSheets.Any(sheet => SheetNameComparison.Comparer.Equals(sheet.Name, cell.Sheet));

    /// <summary>What the report will hold, counted over the sheets chosen, to check before it is shared.</summary>
    public string ContentSummary
    {
        get
        {
            var included = IncludedSheetNames();
            var cells = _workbook.Sheets.Where(sheet => included.Contains(sheet.Name))
                .SelectMany(sheet => sheet.Cells).Where(cell => cell.Formula is not null || cell.Value is not null).ToArray();
            var formulas = cells.Count(cell => cell.Formula is not null);
            return $"含まれるセル：{cells.Length:N0}（うち数式 {formulas:N0}）";
        }
    }

    /// <summary>
    /// The formulas that name a sheet left out. Their text and saved values still show the sheet's name and figures,
    /// so they are counted before the report is shared. Empty when there are none.
    /// </summary>
    public string OutsideReferenceSummary
    {
        get
        {
            var included = IncludedSheetNames();
            var outside = _workbook.Sheets.Where(sheet => included.Contains(sheet.Name))
                .SelectMany(sheet => sheet.Cells)
                .Select(cell => cell.Analysis?.Refs.Select(reference => reference.Sheet)
                    .Where(name => name is not null && !included.Contains(name)).ToArray() ?? [])
                .Where(names => names.Length > 0).ToArray();
            if (outside.Length == 0)
                return "";
            var names = outside.SelectMany(n => n!).Distinct(SheetNameComparison.Comparer).ToArray();
            var shown = string.Join("、", names.Take(3)) + (names.Length > 3 ? $" ほか{names.Length - 3}シート" : "");
            return $"出力しないシート（{shown}）を参照する数式：{outside.Length:N0}。数式の文字列と保存値はそのまま残ります。";
        }
    }

    public bool HasOutsideReferences => OutsideReferenceSummary.Length > 0;

    public bool IsCustomScope => Scope == WorkbookReportScope.SelectedSheets;
    public bool CanContinue => IncludedSheets.Any();
    public string SelectionSummary => $"出力するシート：{IncludedSheets.Count()} / {Sheets.Length}";

    public WorkbookReportOptions BuildOptions() => new(Scope, IncludeReview,
        IsCustomScope ? [.. IncludedSheets.Select(sheet => sheet.Name)] : null,
        OpenAtSelectedCell && CanOpenAtSelectedCell ? SelectedCell : null);

    private HashSet<string> IncludedSheetNames() =>
        IncludedSheets.Select(sheet => sheet.Name).ToHashSet(SheetNameComparison.Comparer);

    [RelayCommand]
    public void SelectAllSheets() => UpdateSheetSelection(_ => true);

    [RelayCommand]
    public void SelectVisibleSheets() => UpdateSheetSelection(sheet => !sheet.IsHidden);

    [RelayCommand]
    public void ClearSheetSelection() => UpdateSheetSelection(_ => false);

    private void UpdateSheetSelection(Func<ReportSheetOption, bool> select)
    {
        _updatingSelection = true;
        try
        {
            foreach (var sheet in Sheets)
                sheet.IsSelected = select(sheet);
        }
        finally
        {
            _updatingSelection = false;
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
        OnPropertyChanged(nameof(ContentSummary));
        OnPropertyChanged(nameof(OutsideReferenceSummary));
        OnPropertyChanged(nameof(HasOutsideReferences));
        OnPropertyChanged(nameof(CanOpenAtSelectedCell));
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
