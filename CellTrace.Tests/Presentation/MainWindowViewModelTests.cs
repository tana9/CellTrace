using CellTrace.Presentation;
using Xunit;

namespace CellTrace.Tests.Presentation;

public sealed class MainWindowViewModelTests
{
    [Fact]
    public void WorkbookActionsFollowReadinessAndBusyState()
    {
        var state = new MainWindowViewModel();
        var changed = new List<string?>();
        state.PropertyChanged += (_, e) => changed.Add(e.PropertyName);

        Assert.False(state.CanOpenWorkbook);
        state.IsReady = true;
        Assert.True(state.CanOpenWorkbook);
        Assert.False(state.CanExportReport);
        state.Workbook = new CellTrace.Domain.Workbooks.WorkbookSnapshot("Sample.xlsx", [], []);
        Assert.True(state.CanExportReport);
        Assert.Equal("Sample.xlsx", state.WorkbookName);
        state.IsBusy = true;
        Assert.False(state.CanExportReport);
        Assert.False(state.CanOpenWorkbook);
        state.IsBusy = false;
        Assert.True(state.CanOpenWorkbook);
        state.Status = "確認用";
        Assert.Equal(3, changed.Count(name => name == nameof(state.CanOpenWorkbook)));
        Assert.Contains(nameof(state.Status), changed);
    }
}