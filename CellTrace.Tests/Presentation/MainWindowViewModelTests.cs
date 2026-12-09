using System.IO;
using CellTrace.Application.Workbooks;
using CellTrace.Domain.Workbooks;
using CellTrace.Presentation;
using Xunit;

namespace CellTrace.Tests.Presentation;

public sealed class MainWindowViewModelTests
{
    [Fact]
    public void LoadingPhaseReportsOnlyKnownProgressAndClearsAfterCompletion()
    {
        var state = CreateState();
        var changes = new List<string?>();
        state.PropertyChanged += (_, e) => changes.Add(e.PropertyName);
        state.LoadingWorkbook = new("大きいブック.xlsx");
        Assert.True(state.IsLoadingWorkbook);
        Assert.True(state.LoadingWorkbook.IsIndeterminate);
        Assert.Equal("Excelを解析中…", state.LoadingWorkbook.Title);
        Assert.Equal("大きいブック.xlsx", state.LoadingWorkbook.FileName);
        Assert.True(state.CancelLoadingCommand.CanExecute(null));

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
        Assert.False(state.CancelLoadingCommand.CanExecute(null));
        Assert.Equal(2, changes.Count(x => x == nameof(MainWindowViewModel.IsLoadingWorkbook)));
    }

    [Fact]
    public void LoadErrorIdentifiesAttemptedAndStillDisplayedWorkbooks()
    {
        var state = CreateState();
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
    public void LoadErrorExplainsCommonFailuresWithoutLibraryJargon()
    {
        Assert.Equal("対応形式は .xlsx のみです。",
            WorkbookLoadError.Describe(new WorkbookNotSupportedException("対応形式は .xlsx のみです。")));
        Assert.Contains("見つかりません", WorkbookLoadError.Describe(new FileNotFoundException("Could not find file")));
        Assert.Contains("権限", WorkbookLoadError.Describe(new UnauthorizedAccessException("Access denied")));
        Assert.Contains("壊れている", WorkbookLoadError.Describe(new InvalidDataException("End of Central Directory")));
        // Unknown failures keep the original text as a detail for troubleshooting.
        var unknown = WorkbookLoadError.Describe(new InvalidOperationException("boom"));
        Assert.Contains("予期しない", unknown);
        Assert.Contains("boom", unknown);

        var error = WorkbookLoadError.FromException("新しい.xlsx", new FileNotFoundException(), "前の.xlsx");
        Assert.Contains("見つかりません", error.Status);
        Assert.Contains("前の.xlsx", error.CurrentView);
    }

    [Fact]
    public void WorkbookActionsFollowReadinessAndBusyState()
    {
        var state = CreateState();
        var changed = new List<string?>();
        state.PropertyChanged += (_, e) => changed.Add(e.PropertyName);

        Assert.False(state.CanOpenWorkbook);
        state.IsReady = true;
        Assert.True(state.CanOpenWorkbook);
        Assert.False(state.CanExportReport);
        Assert.Equal("ここに Excel ブックをドロップ", state.DropCueText);
        state.Workbook = new WorkbookSnapshot("Sample.xlsx", [], []);
        Assert.True(state.CanExportReport);
        Assert.Equal("Sample.xlsx", state.WorkbookName);
        Assert.Contains("切り替え", state.DropCueText);
        state.IsBusy = true;
        Assert.False(state.CanExportReport);
        Assert.False(state.CanOpenWorkbook);
        state.IsBusy = false;
        Assert.True(state.CanOpenWorkbook);
        state.Status = "確認用";
        Assert.Equal(3, changed.Count(name => name == nameof(state.CanOpenWorkbook)));
        Assert.Contains(nameof(state.Status), changed);
    }

    [Fact]
    public async Task OpensWorkbookThroughViewAndReportsProgress()
    {
        var view = new FakeView();
        var state = CreateState(new FakeReader());
        await state.OpenAsync(@"C:\data\売上.xlsx");
        Assert.Null(state.Workbook); // Not attached to a view yet: nothing happens.

        state.AttachView(view);
        Assert.True(state.CanOpenWorkbook);
        await state.OpenAsync(@"C:\data\売上.xlsx");

        Assert.Equal("売上.xlsx", Assert.Single(view.Shown).FileName);
        Assert.Same(view.Shown[0], state.Workbook);
        Assert.Equal("読み取り専用", state.Status);
        Assert.False(state.IsBusy);
        Assert.False(state.IsLoadingWorkbook);
        Assert.False(state.HasLoadError);
    }

    [Fact]
    public async Task FailedLoadKeepsPreviousWorkbookAndExplainsTheCause()
    {
        var reader = new FakeReader();
        var state = CreateState(reader);
        state.AttachView(new FakeView());
        await state.OpenAsync(@"C:\data\前.xlsx");

        reader.Failure = new FileNotFoundException("Could not find file");
        await state.OpenAsync(@"C:\data\ない.xlsx");

        Assert.Equal("前.xlsx", state.Workbook?.FileName);
        Assert.True(state.HasLoadError);
        Assert.Contains("ない.xlsx", state.LoadError!.Title);
        Assert.Contains("見つかりません", state.Status);

        state.DismissLoadErrorCommand.Execute(null);
        Assert.False(state.HasLoadError);
        Assert.Equal("読み取り専用", state.Status);
    }

    [Fact]
    public async Task CancelReturnsToPreviousWorkbookWithoutAnError()
    {
        var view = new FakeView();
        var state = CreateState(new FakeReader());
        state.AttachView(view);
        await state.OpenAsync(@"C:\data\前.xlsx");

        view.Block = true;
        var opening = state.OpenAsync(@"C:\data\大きい.xlsx");
        Assert.True(state.IsLoadingWorkbook);
        state.CancelLoadingCommand.Execute(null);
        await opening;

        Assert.Equal("前.xlsx", state.Workbook?.FileName);
        Assert.False(state.HasLoadError);
        Assert.Contains("中止", state.Status);
        Assert.False(state.IsBusy);
    }

    [Fact]
    public async Task ExportReportsSuccessAndFailureInStatus()
    {
        var writer = new FakeWriter();
        var state = CreateState(new FakeReader(), writer);
        state.AttachView(new FakeView());
        await state.OpenAsync(@"C:\data\売上.xlsx");

        await state.ExportAsync(@"C:\out\売上-CellTrace.html", new WorkbookReportOptions());
        Assert.Equal(@"C:\out\売上-CellTrace.html", writer.Path);
        Assert.Equal("HTMLを保存しました: 売上-CellTrace.html", state.Status);

        writer.Failure = new InvalidOperationException("disk gone");
        await state.ExportAsync(@"C:\out\again.html", new WorkbookReportOptions());
        Assert.Equal("HTMLを保存できませんでした: disk gone", state.Status);
        Assert.False(state.IsBusy);
    }

    private static MainWindowViewModel CreateState(FakeReader? reader = null, FakeWriter? writer = null) =>
        new(new OpenWorkbook(reader ?? new FakeReader()),
            new ExportWorkbookReport(writer ?? new FakeWriter(), new ReviewWorkbook(new NoReview())));

    private sealed class FakeReader : IWorkbookReader
    {
        public Exception? Failure { get; set; }

        public WorkbookSnapshot Read(string path, CancellationToken cancellationToken = default) =>
            Failure is { } failure ? throw failure
                : new WorkbookSnapshot(Path.GetFileName(path), [new("Sheet1", [], [])], []);

        public WorkbookSnapshot Read(Func<Stream> openStream, string fileName, CancellationToken cancellationToken = default) =>
            Read(fileName, cancellationToken);
    }

    private sealed class FakeView : IWorkbookView
    {
        public List<WorkbookSnapshot> Shown { get; } = [];
        public bool Block { get; set; }

        public async Task ShowWorkbookAsync(WorkbookSnapshot workbook, Action<int, int>? progress, CancellationToken cancellationToken)
        {
            progress?.Invoke(0, 1);
            if (Block)
                await Task.Delay(Timeout.Infinite, cancellationToken);
            Shown.Add(workbook);
        }
    }

    private sealed class FakeWriter : IWorkbookReportWriter
    {
        public string? Path { get; private set; }
        public Exception? Failure { get; set; }

        public void Write(string path, WorkbookSnapshot workbook, WorkbookReportOptions options)
        {
            if (Failure is not null)
                throw Failure;
            Path = path;
        }
    }

    private sealed class NoReview : IFormulaReview
    {
        public FormulaReviewFinding[] Find(SheetSnapshot sheet) => [];
    }
}
