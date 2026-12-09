using CellTrace.Presentation;
using Xunit;

namespace CellTrace.Tests.Presentation;

public sealed class MainWindowViewModelTests
{
    [Fact]
    public void LoadingPhaseReportsOnlyKnownProgressAndClearsAfterCompletion()
    {
        var state = new MainWindowViewModel();
        var changes = new List<string?>();
        state.PropertyChanged += (_, e) => changes.Add(e.PropertyName);
        state.LoadingWorkbook = new("大きいブック.xlsx");
        Assert.True(state.IsLoadingWorkbook);
        Assert.True(state.LoadingWorkbook.IsIndeterminate);
        Assert.Equal("Excelを解析中…", state.LoadingWorkbook.Title);
        Assert.Equal("大きいブック.xlsx", state.LoadingWorkbook.FileName);

        state.LoadingWorkbook = new("大きいブック.xlsx", 4_000, 10_000);
        Assert.False(state.LoadingWorkbook.IsIndeterminate);
        Assert.Equal(40d, state.LoadingWorkbook.Percent);
        Assert.Equal("画面を準備中…", state.LoadingWorkbook.Title);
        Assert.Contains("セル", state.LoadingWorkbook.Detail);

        state.LoadingWorkbook = new("空.xlsx", 0, 0);
        Assert.True(state.LoadingWorkbook.IsIndeterminate);
        Assert.Equal(0d, state.LoadingWorkbook.Percent);
        Assert.DoesNotContain("0 / 0", state.LoadingWorkbook.Detail);

        state.LoadingWorkbook = null;
        Assert.False(state.IsLoadingWorkbook);
        Assert.Equal(2, changes.Count(x => x == nameof(MainWindowViewModel.IsLoadingWorkbook)));
    }

    [Fact]
    public void LoadErrorIdentifiesAttemptedAndStillDisplayedWorkbooks()
    {
        var state = new MainWindowViewModel();
        Assert.False(state.HasLoadError);

        state.LoadError = new("新しい.xlsx", "ファイルが見つかりません。", "前の.xlsx");
        Assert.True(state.HasLoadError);
        Assert.Contains("新しい.xlsx", state.LoadError.Title);
        Assert.Contains("前の.xlsx", state.LoadError.CurrentView);
        Assert.Contains("ファイルが見つかりません。", state.LoadError.Status);

        state.LoadError = new("新しい.xlsx", "破損したファイル", null);
        Assert.Contains("まだブックは開いていません", state.LoadError.CurrentView);
        state.LoadError = null;
        Assert.False(state.HasLoadError);
    }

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