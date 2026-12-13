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
    private SheetSnapshot[]? _included;
    private ReportContents? _contents;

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

    /// <summary>Whether the report opens on the selected cell with its sources open a few levels deep.</summary>
    [ObservableProperty]
    public partial bool OpenAtSelectedCell { get; set; }

    public string SelectedCellLabel => SelectedCell is { } cell
        ? $"選んでいるセル（{cell.Sheet}!{cell.Address}）を選び、参照元を3段目まで開いた状態で始める"
        : "";

    /// <summary>Whether the selected cell's sheet is among those exported, so the report can open on it.</summary>
    public bool CanOpenAtSelectedCell => SelectedCell is { } cell
        && IncludedSheets.Any(sheet => SheetNameComparison.Comparer.Equals(sheet.Name, cell.Sheet));

    /// <summary>What the report will hold, counted over the sheets chosen, to check before it is shared.</summary>
    public string ContentSummary => $"含まれるセル：{Contents.Cells:N0}（うち数式 {Contents.Formulas:N0}）";

    /// <summary>The formulas that name a sheet left out, and those sheets; empty when there are none.</summary>
    public string OutsideReferenceSummary
    {
        get
        {
            if (Contents.OutsideFormulas == 0)
                return "";
            var names = Contents.OutsideSheets;
            var shown = string.Join("、", names.Take(3)) + (names.Length > 3 ? $" ほか{names.Length - 3}シート" : "");
            return $"出力しないシート（{shown}）を参照する数式：{Contents.OutsideFormulas:N0}。数式の文字列と保存値はそのまま残ります。";
        }
    }

    public bool HasOutsideReferences => Contents.OutsideFormulas > 0;

    public bool IsCustomScope => Scope == WorkbookReportScope.SelectedSheets;
    public bool CanContinue => IncludedSheets.Length > 0;
    public string SelectionSummary => $"出力するシート：{IncludedSheets.Length} / {Sheets.Length}";

    public WorkbookReportOptions BuildOptions() => SheetChoice() with
    {
        IncludeReview = IncludeReview,
        StartCell = OpenAtSelectedCell && CanOpenAtSelectedCell ? SelectedCell : null
    };

    private WorkbookReportOptions SheetChoice() => new(Scope,
        SheetNames: IsCustomScope ? [.. Sheets.Where(sheet => sheet.IsSelected).Select(sheet => sheet.Name)] : null);

    /// <summary>The sheets chosen, by the rule the export itself uses.</summary>
    private SheetSnapshot[] IncludedSheets => _included ??= ReportSheets.Select(_workbook, SheetChoice());

    private ReportContents Contents => _contents ??= ReportContents.Of(IncludedSheets);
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

    partial void OnScopeChanged(WorkbookReportScope value) => ForgetSelection();

    /// <summary>The chosen sheets changed: what they hold is counted again when it is next shown.</summary>
    private void ForgetSelection()
    {
        _included = null;
        _contents = null;
    }

    private void NotifySelection()
    {
        ForgetSelection();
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
