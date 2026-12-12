using CellTrace.Application.Viewer;
using CellTrace.Application.Workbooks;
using CellTrace.Domain.Workbooks;
using CellTrace.Presentation.ViewModels;
using NUnit.Framework;

namespace CellTrace.Tests.Presentation;

public sealed class ReportOptionsViewModelTests
{
    [Test]
    public void DefaultsToVisibleAndRequiresExplicitSelectionInCustomMode()
    {
        var state = new ReportOptionsViewModel(new WorkbookSnapshot("Book.xlsx",
            [new SheetSnapshot("公開", [], []), new SheetSnapshot("内部", [], [], IsHidden: true)], []));

        Assert.That(state.Scope, Is.EqualTo(WorkbookReportScope.VisibleSheets));
        Assert.That(state.SelectionSummary, Is.EqualTo("出力するシート：1 / 2"));
        Assert.That(state.CanContinue, Is.True);
        Assert.That(state.BuildOptions().IncludeReview, Is.False);
        Assert.That(state.BuildOptions().Scope, Is.EqualTo(WorkbookReportScope.VisibleSheets));

        state.Scope = WorkbookReportScope.SelectedSheets;
        Assert.That(state.CanContinue, Is.False);
        Assert.That(state.Sheets[1].Label, Does.Contain("非表示"));
        state.Sheets[1].IsSelected = true;
        Assert.That(state.CanContinue, Is.True);
        Assert.That(Enumerable.Single(state.BuildOptions().SheetNames!), Is.EqualTo("内部"));
        state.IncludeReview = true;
        Assert.That(state.BuildOptions().IncludeReview, Is.True);

        state.SelectAllSheets();
        Assert.That(state.BuildOptions().SheetNames!, Is.EqualTo(["公開", "内部"]));
        Assert.That(state.SelectionSummary, Is.EqualTo("出力するシート：2 / 2"));
        state.SelectVisibleSheets();
        Assert.That(Enumerable.Single(state.BuildOptions().SheetNames!), Is.EqualTo("公開"));
        Assert.That(state.SelectionSummary, Is.EqualTo("出力するシート：1 / 2"));
        state.ClearSheetSelection();
        Assert.That(state.CanContinue, Is.False);
        Assert.That(state.BuildOptions().SheetNames!, Is.Empty);

        state.Scope = WorkbookReportScope.AllSheets;
        Assert.That(state.SelectionSummary, Is.EqualTo("出力するシート：2 / 2"));
        Assert.That(state.BuildOptions().SheetNames, Is.Null);
    }

    [Test]
    public void CountsWhatTheReportHoldsAndOffersTheSelectedCell()
    {
        FormulaAnalysis Refs(params string[] sheets) => new([.. sheets.Select(sheet => new FormulaReference(sheet, "A1"))], []);
        CellSnapshot Formula(string address, FormulaAnalysis analysis) =>
            new(address, "=X", "1", CellValueType.Number, CellValueState.Cached, "General", 0, Analysis: analysis);
        var state = new ReportOptionsViewModel(new WorkbookSnapshot("Book.xlsx",
        [
            new SheetSnapshot("集計", [Formula("A1", Refs("集計", "内部")), Formula("A2", Refs("内部")),
                new("A3", null, "x", CellValueType.Text, CellValueState.Input, "General", 0),
                new("A4", null, null, CellValueType.Blank, CellValueState.Input, "General", 0)], []),
            new SheetSnapshot("内部", [new("A1", null, "秘", CellValueType.Text, CellValueState.Input, "General", 0)], [],
                IsHidden: true)
        ], []), new ReportStartCell("集計", "A2"));

        Assert.That(state.ContentSummary, Is.EqualTo("含まれるセル：3（うち数式 2）"));
        Assert.That(state.OutsideReferenceSummary, Does.StartWith("出力しないシート（内部）を参照する数式：2。"));
        Assert.That(state.SelectedCellLabel, Does.Contain("集計!A2"));
        Assert.That(state.BuildOptions().StartCell, Is.EqualTo(new ReportStartCell("集計", "A2")));

        state.Scope = WorkbookReportScope.AllSheets;
        Assert.That(state.ContentSummary, Is.EqualTo("含まれるセル：4（うち数式 2）"));
        Assert.That(state.HasOutsideReferences, Is.False);

        state.OpenAtSelectedCell = false;
        Assert.That(state.BuildOptions().StartCell, Is.Null);
        state.OpenAtSelectedCell = true;
        state.Scope = WorkbookReportScope.SelectedSheets;
        state.Sheets[1].IsSelected = true;
        Assert.That(state.CanOpenAtSelectedCell, Is.False, "the selected cell's sheet is left out");
        Assert.That(state.BuildOptions().StartCell, Is.Null);
    }
}
