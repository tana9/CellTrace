using CellTrace.Application.Workbooks;
using CellTrace.Domain.Workbooks;
using CellTrace.Presentation;
using Xunit;

namespace CellTrace.Tests.Presentation;

public sealed class ReportOptionsViewModelTests
{
    [Fact]
    public void DefaultsToVisibleAndRequiresExplicitSelectionInCustomMode()
    {
        var state = new ReportOptionsViewModel(new WorkbookSnapshot("Book.xlsx",
            [new SheetSnapshot("公開", [], []), new SheetSnapshot("内部", [], [], IsHidden: true)], []));

        Assert.Equal(WorkbookReportScope.VisibleSheets, state.Scope);
        Assert.Equal("出力するシート：1 / 2", state.SelectionSummary);
        Assert.True(state.CanContinue);
        Assert.False(state.BuildOptions().IncludeReview);
        Assert.Equal(WorkbookReportFormat.Static, state.BuildOptions().Format);
        state.Format = WorkbookReportFormat.Interactive;
        Assert.Equal(WorkbookReportFormat.Interactive, state.BuildOptions().Format);
        Assert.Equal(WorkbookReportScope.VisibleSheets, state.BuildOptions().Scope);

        state.Scope = WorkbookReportScope.SelectedSheets;
        Assert.False(state.CanContinue);
        Assert.Contains("非表示", state.Sheets[1].Label);
        state.Sheets[1].IsSelected = true;
        Assert.True(state.CanContinue);
        Assert.Equal("内部", Assert.Single(state.BuildOptions().SheetNames!));
        state.IncludeReview = true;
        Assert.True(state.BuildOptions().IncludeReview);

        state.SelectAllSheets();
        Assert.Equal(new[] { "公開", "内部" }, state.BuildOptions().SheetNames!);
        Assert.Equal("出力するシート：2 / 2", state.SelectionSummary);
        state.SelectVisibleSheets();
        Assert.Equal("公開", Assert.Single(state.BuildOptions().SheetNames!));
        Assert.Equal("出力するシート：1 / 2", state.SelectionSummary);
        state.ClearSheetSelection();
        Assert.False(state.CanContinue);
        Assert.Empty(state.BuildOptions().SheetNames!);

        state.Scope = WorkbookReportScope.AllSheets;
        Assert.Equal("出力するシート：2 / 2", state.SelectionSummary);
        Assert.Null(state.BuildOptions().SheetNames);
    }
}
