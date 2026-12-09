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
        Assert.That(state.BuildOptions().SheetNames!, Is.EqualTo(new[] { "公開", "内部" }));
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
}
