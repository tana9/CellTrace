using System.IO;
using CellTrace.Application.Workbooks;
using CellTrace.Domain.Workbooks;
using CellTrace.Presentation;
using Xunit;

namespace CellTrace.Tests.Presentation;

public sealed class MainWindowViewModelTests : IDisposable
{
    private readonly DirectoryInfo data = Directory.CreateTempSubdirectory("CellTrace-vm-");
    private readonly List<(string Path, Action Changed)> watched = [];
    private int watchersDisposed;

    public void Dispose() => data.Delete(recursive: true);

    [Fact]
    public void LoadProgressReportsOnlyKnownProgress()
    {
        WorkbookLoadProgress parsing = new("大きいブック.xlsx");
        Assert.True(parsing.IsIndeterminate);
        Assert.Equal("Excelを解析中…", parsing.Title);
        Assert.Equal("大きいブック.xlsx", parsing.FileName);

        WorkbookLoadProgress showing = new("大きいブック.xlsx", 4_000, 10_000);
        Assert.False(showing.IsIndeterminate);
        Assert.Equal(40d, showing.Percent);
        Assert.Equal("画面を準備中…", showing.Title);
        Assert.Contains("セル", showing.Detail);

        WorkbookLoadProgress empty = new("空.xlsx", 0, 0);
        Assert.True(empty.IsIndeterminate);
        Assert.Equal(0d, empty.Percent);
        Assert.DoesNotContain("0 / 0", empty.Detail);
    }

    [Fact]
    public void LoadErrorIdentifiesAttemptedAndStillDisplayedWorkbooks()
    {
        WorkbookLoadError error = new("新しい.xlsx", "ファイルが見つかりません。", "前の.xlsx");
        Assert.Contains("新しい.xlsx", error.Title);
        Assert.Contains("前の.xlsx", error.CurrentView);
        Assert.Contains("ファイルが見つかりません。", error.Status);
        Assert.Contains("まだブックは開いていません", new WorkbookLoadError("新しい.xlsx", "破損", null).CurrentView);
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
        Assert.True(WorkbookLoadError.IsUnexpected(new InvalidOperationException()));
        Assert.True(WorkbookLoadError.IsUnexpected(new IOException()));
        Assert.False(WorkbookLoadError.IsUnexpected(new FileNotFoundException()));
        Assert.False(WorkbookLoadError.IsUnexpected(WorkbookNotSupportedException.Corrupt()));
    }

    [Fact]
    public async Task WorkbookActionsFollowReadinessAndBusyState()
    {
        var view = new FakeView();
        var state = CreateState();
        Assert.False(state.CanOpenWorkbook);
        Assert.Equal("ここに Excel ブックをドロップ", state.DropCueText);
        Assert.StartsWith("CellTrace ", state.WindowTitle);

        await state.AttachViewAsync(view);
        Assert.True(state.CanOpenWorkbook);
        Assert.False(state.CanExportReport);
        Assert.False(state.CanReload);

        view.Block = true;
        var opening = state.OpenAsync(Workbook("売上.xlsx"));
        Assert.True(state.IsBusy);
        Assert.True(state.IsLoadingWorkbook);
        Assert.False(state.CanOpenWorkbook);
        Assert.True(state.CancelLoadingCommand.CanExecute(null));
        view.Release();
        await opening;

        Assert.False(state.IsLoadingWorkbook);
        Assert.False(state.CancelLoadingCommand.CanExecute(null));
        Assert.True(state.CanExportReport);
        Assert.True(state.CanReload);
        Assert.Equal("売上.xlsx", state.WorkbookName);
        Assert.Equal("売上.xlsx - CellTrace " + AppInfo.Version, state.WindowTitle);
        Assert.Contains("切り替え", state.DropCueText);
    }

    [Fact]
    public async Task OpenBeforeTheViewIsReadyWaitsAndOpensTheLatestRequest()
    {
        var view = new FakeView();
        var state = CreateState();
        await state.OpenAsync(Workbook("古い.xlsx"));
        await state.OpenAsync(Workbook("起動時.xlsx"));
        Assert.Null(state.Workbook);

        await state.AttachViewAsync(view);
        Assert.Equal("起動時.xlsx", Assert.Single(view.Shown).FileName);
        Assert.Equal("読み取り専用", state.Status);
        Assert.False(state.HasLoadError);
    }

    [Fact]
    public async Task OpenWhileLoadingSwitchesToTheNewerWorkbook()
    {
        var view = new FakeView { Block = true };
        var state = CreateState();
        await state.AttachViewAsync(view);
        var first = state.OpenAsync(Workbook("一つ目.xlsx"));
        Assert.True(state.IsLoadingWorkbook);
        view.Block = false; // the first load stays blocked until it is cancelled

        await state.OpenAsync(Workbook("二つ目.xlsx"));
        await state.OpenAsync(Workbook("三つ目.xlsx")); // the latest request wins
        await first;

        Assert.Equal("三つ目.xlsx", state.Workbook?.FileName);
        Assert.Equal(["三つ目.xlsx"], view.Shown.Select(w => w.FileName));
        Assert.False(state.HasLoadError);
        Assert.False(state.IsBusy);
        Assert.Equal("読み取り専用", state.Status);
    }

    [Fact]
    public async Task FailedLoadKeepsPreviousWorkbookExplainsTheCauseAndLogsOnlyTheUnexpected()
    {
        var reader = new FakeReader();
        var log = new ErrorLog(Path.Combine(data.FullName, "logs", "test.log"));
        var state = CreateState(reader, log: log);
        await state.AttachViewAsync(new FakeView());
        await state.OpenAsync(Workbook("前.xlsx"));

        reader.Failure = new FileNotFoundException("Could not find file");
        await state.OpenAsync(Workbook("ない.xlsx"));
        Assert.Equal("前.xlsx", state.Workbook?.FileName);
        Assert.True(state.HasLoadError);
        Assert.Contains("ない.xlsx", state.LoadError!.Title);
        Assert.Contains("見つかりません", state.Status);
        Assert.False(state.LoadError.IsLogged);
        Assert.False(File.Exists(log.Path));

        state.DismissLoadErrorCommand.Execute(null);
        Assert.False(state.HasLoadError);
        Assert.Equal("読み取り専用", state.Status);

        reader.Failure = new InvalidOperationException("parser bug");
        await state.OpenAsync(Workbook("変.xlsx"));
        Assert.Contains("parser bug", File.ReadAllText(log.Path));
        // The banner offers the log only when something was written to it.
        Assert.True(state.LoadError!.IsLogged);
    }

    [Fact]
    public async Task CancelReturnsToPreviousWorkbookWithoutAnError()
    {
        var view = new FakeView();
        var state = CreateState();
        await state.AttachViewAsync(view);
        await state.OpenAsync(Workbook("前.xlsx"));

        view.Block = true;
        var opening = state.OpenAsync(Workbook("大きい.xlsx"));
        Assert.True(state.IsLoadingWorkbook);
        state.CancelLoadingCommand.Execute(null);
        await opening;

        Assert.Equal("前.xlsx", state.Workbook?.FileName);
        Assert.False(state.HasLoadError);
        Assert.Contains("中止", state.Status);
        Assert.False(state.IsBusy);
    }

    [Fact]
    public async Task RecentWorkbooksListOpenedFilesAndDropMissingOnes()
    {
        var reader = new FakeReader();
        var recent = new RecentWorkbooks(Path.Combine(data.FullName, "recent.json"));
        var state = CreateState(reader, recent);
        await state.AttachViewAsync(new FakeView());
        var first = Workbook("一.xlsx");
        var second = Workbook("二.xlsx");

        await state.OpenAsync(first);
        await state.OpenAsync(second);
        await state.OpenSampleAsync();
        Assert.Equal([second, first], state.RecentWorkbooks);
        Assert.Equal([second, first], recent.Load());

        reader.Failure = new FileNotFoundException();
        await state.OpenAsync(first);
        Assert.Equal([second], state.RecentWorkbooks);

        state.ClearRecentWorkbooks();
        Assert.Empty(state.RecentWorkbooks);
        Assert.Empty(recent.Load());
    }

    [Fact]
    public async Task ChangedFileOffersReloadThatReadsTheSameFileAgain()
    {
        var reader = new FakeReader();
        var view = new FakeView();
        var state = CreateState(reader);
        await state.AttachViewAsync(view);
        var path = Workbook("売上.xlsx");
        await state.OpenAsync(path);
        Assert.Equal(path, Assert.Single(watched).Path);
        Assert.False(state.IsWorkbookOutdated);

        watched[0].Changed();
        Assert.True(state.IsWorkbookOutdated);
        Assert.True(state.ReloadCommand.CanExecute(null));
        await state.ReloadCommand.ExecuteAsync(null);

        Assert.Equal(2, view.Shown.Count);
        Assert.Equal([path, path], reader.Paths);
        // Reading the same file again keeps the user's place; a different file starts at its first sheet.
        Assert.Equal([false, true], view.KeptPosition);
        Assert.False(state.IsWorkbookOutdated);
        Assert.Equal(1, watchersDisposed); // the first watcher was replaced

        // The bundled sample has no file to watch or reload.
        await state.OpenSampleAsync();
        Assert.False(view.KeptPosition[^1]);
        Assert.Equal(2, watchersDisposed);
        Assert.False(state.CanReload);
        state.NotifyWorkbookFileChanged();
        Assert.False(state.IsWorkbookOutdated);
    }

    [Fact]
    public async Task SaveDuringInitialLoadMarksTheResultOutdated()
    {
        var view = new FakeView { Block = true };
        var state = CreateState();
        await state.AttachViewAsync(view);
        var path = Workbook("売上.xlsx");

        var opening = state.OpenAsync(path);
        var candidate = Assert.Single(watched);
        Assert.Equal(path, candidate.Path);
        candidate.Changed();
        Assert.False(state.IsWorkbookOutdated);

        view.Release();
        await opening;
        Assert.True(state.IsWorkbookOutdated);
    }

    [Fact]
    public async Task CancelKeepsThePreviousWatcherAndIgnoresTheCancelledWatchersCallbacks()
    {
        var view = new FakeView();
        var state = CreateState();
        await state.AttachViewAsync(view);
        await state.OpenAsync(Workbook("前.xlsx"));

        view.Block = true;
        var opening = state.OpenAsync(Workbook("後.xlsx"));
        var abandoned = watched[1];
        state.CancelLoadingCommand.Execute(null);
        await opening;

        abandoned.Changed();
        Assert.False(state.IsWorkbookOutdated);
        Assert.Equal(1, watchersDisposed);

        watched[0].Changed();
        Assert.True(state.IsWorkbookOutdated);
    }

    [Fact]
    public async Task ReloadTracksSavesDuringTheReadAndIgnoresCallbacksFromReplacedWatchers()
    {
        var view = new FakeView();
        var state = CreateState();
        await state.AttachViewAsync(view);
        await state.OpenAsync(Workbook("前.xlsx"));

        view.Block = true;
        var reloading = state.ReloadCommand.ExecuteAsync(null);
        watched[1].Changed();
        view.Release();
        await reloading;
        Assert.True(state.IsWorkbookOutdated);

        await state.OpenAsync(Workbook("後.xlsx"));
        Assert.False(state.IsWorkbookOutdated);
        watched[0].Changed();
        watched[1].Changed();
        Assert.False(state.IsWorkbookOutdated);
        watched[2].Changed();
        Assert.True(state.IsWorkbookOutdated);
    }

    [Fact]
    public async Task SheetSwitchingGoesThroughTheViewAndReportsFailure()
    {
        var view = new FakeView();
        var state = CreateState();
        await state.AttachViewAsync(view);
        Assert.False(await state.SwitchSheetAsync(1)); // nothing open yet
        await state.OpenAsync(Workbook("売上.xlsx"));

        Assert.True(await state.SwitchSheetAsync(-1));
        Assert.Equal([-1], view.Steps);
        view.SwitchFailure = new InvalidOperationException();
        Assert.False(await state.SwitchSheetAsync(1));
        Assert.Equal("シートを切り替えられませんでした。", state.Status);
    }

    [Fact]
    public async Task ExportReportsSuccessAndFailureInStatus()
    {
        var writer = new FakeWriter();
        var state = CreateState(writer: writer, log: new ErrorLog(Path.Combine(data.FullName, "export.log")));
        await state.AttachViewAsync(new FakeView());
        await state.OpenAsync(Workbook("売上.xlsx"));

        await state.ExportAsync(@"C:\out\売上-CellTrace.html", new WorkbookReportOptions());
        Assert.Equal(@"C:\out\売上-CellTrace.html", writer.Path);
        Assert.Equal("HTMLを保存しました: 売上-CellTrace.html", state.Status);

        writer.Failure = new InvalidOperationException("disk gone");
        await state.ExportAsync(@"C:\out\again.html", new WorkbookReportOptions());
        Assert.Equal("HTMLを保存できませんでした: disk gone", state.Status);
        Assert.False(state.IsBusy);
    }

    [Fact]
    public void ErrorLogAppendsEntriesAndKeepsOnePreviousFile()
    {
        var log = new ErrorLog(Path.Combine(data.FullName, "logs", "celltrace.log"));
        log.Write("テスト", new InvalidOperationException("first"));
        var text = File.ReadAllText(log.Path);
        Assert.Contains("テスト", text);
        Assert.Contains("first", text);
        Assert.Contains(AppInfo.FullVersion, text);

        File.WriteAllText(log.Path, new string('x', (int)ErrorLog.MaximumBytes + 1));
        log.Write("テスト", new InvalidOperationException("second"));
        Assert.Contains("second", File.ReadAllText(log.Path));
        Assert.DoesNotContain("second", File.ReadAllText(log.Path + ".old"));
    }

    private string Workbook(string name) => Path.Combine(data.FullName, name);

    private MainWindowViewModel CreateState(FakeReader? reader = null, RecentWorkbooks? recent = null,
        FakeWriter? writer = null, ErrorLog? log = null) =>
        new(new OpenWorkbook(reader ?? new FakeReader()),
            new ExportWorkbookReport(writer ?? new FakeWriter(), new ReviewWorkbook(new NoReview())),
            recent ?? new RecentWorkbooks(Path.Combine(data.FullName, "recent-" + Guid.NewGuid() + ".json")),
            (path, changed) =>
            {
                watched.Add((path, changed));
                return new Disposable(() => watchersDisposed++);
            },
            log ?? new ErrorLog(Path.Combine(data.FullName, "unused.log")));

    private sealed class FakeReader : IWorkbookReader
    {
        public Exception? Failure { get; set; }
        public List<string> Paths { get; } = [];

        public WorkbookSnapshot Read(string path, CancellationToken cancellationToken = default)
        {
            if (Failure is { } failure)
                throw failure;
            Paths.Add(path);
            return new WorkbookSnapshot(Path.GetFileName(path), [new("Sheet1", [], [])], []);
        }

        public WorkbookSnapshot Read(Func<Stream> openStream, string fileName, CancellationToken cancellationToken = default) =>
            new(fileName, [new("Sheet1", [], [])], []);
    }

    private sealed class FakeView : IWorkbookView
    {
        private TaskCompletionSource release = new(TaskCreationOptions.RunContinuationsAsynchronously);
        public List<WorkbookSnapshot> Shown { get; } = [];
        public List<bool> KeptPosition { get; } = [];
        public List<int> Steps { get; } = [];
        public bool Block { get; set; }
        public Exception? SwitchFailure { get; set; }

        public void Release()
        {
            Block = false;
            release.TrySetResult();
            release = new(TaskCreationOptions.RunContinuationsAsynchronously);
        }

        public async Task ShowWorkbookAsync(WorkbookSnapshot workbook, Action<int, int>? progress, bool keepPosition,
            CancellationToken cancellationToken)
        {
            progress?.Invoke(0, 1);
            KeptPosition.Add(keepPosition);
            if (Block)
                await release.Task.WaitAsync(cancellationToken);
            Shown.Add(workbook);
        }

        public Task<bool> SwitchSheetAsync(int step)
        {
            if (SwitchFailure is not null)
                throw SwitchFailure;
            Steps.Add(step);
            return Task.FromResult(true);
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

    private sealed class Disposable(Action dispose) : IDisposable
    {
        public void Dispose() => dispose();
    }
}
