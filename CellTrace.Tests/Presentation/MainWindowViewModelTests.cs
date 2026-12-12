using System.IO;
using CellTrace.Application.Desktop;
using CellTrace.Application.Viewer;
using CellTrace.Application.Workbooks;
using CellTrace.Domain.Workbooks;
using CellTrace.Infrastructure.Desktop;
using CellTrace.Presentation.ViewModels;
using NUnit.Framework;

namespace CellTrace.Tests.Presentation;

public sealed class MainWindowViewModelTests : IDisposable
{
    private readonly DirectoryInfo _data = Directory.CreateTempSubdirectory("CellTrace-vm-");
    private readonly RecordingFileWatcher _watcher = new();
    private readonly List<string> _revealed = [];

    public void Dispose() => _data.Delete(recursive: true);

    [Test]
    public void LoadProgressReportsOnlyKnownProgress()
    {
        WorkbookLoadProgress parsing = new("大きいブック.xlsx");
        Assert.That(parsing.IsIndeterminate, Is.True);
        Assert.That(parsing.Title, Is.EqualTo("Excelを解析中…"));
        Assert.That(parsing.FileName, Is.EqualTo("大きいブック.xlsx"));

        WorkbookLoadProgress showing = new("大きいブック.xlsx", 4_000, 10_000);
        Assert.That(showing.IsIndeterminate, Is.False);
        Assert.That(showing.Percent, Is.EqualTo(40d));
        Assert.That(showing.Title, Is.EqualTo("画面を準備中…"));
        Assert.That(showing.Detail, Does.Contain("セル"));

        WorkbookLoadProgress empty = new("空.xlsx", 0, 0);
        Assert.That(empty.IsIndeterminate, Is.True);
        Assert.That(empty.Percent, Is.EqualTo(0d));
        Assert.That(empty.Detail, Does.Not.Contain("0 / 0"));
    }

    [Test]
    public void LoadErrorIdentifiesAttemptedAndStillDisplayedWorkbooks()
    {
        WorkbookLoadError error = new("新しい.xlsx", "ファイルが見つかりません。", "前の.xlsx");
        Assert.That(error.Title, Does.Contain("新しい.xlsx"));
        Assert.That(error.CurrentView, Does.Contain("前の.xlsx"));
        Assert.That(error.Status, Does.Contain("ファイルが見つかりません。"));
        Assert.That(new WorkbookLoadError("新しい.xlsx", "破損", null).CurrentView, Does.Contain("まだブックは開いていません"));
    }

    [Test]
    public void LoadErrorExplainsCommonFailuresWithoutLibraryJargon()
    {
        Assert.That(WorkbookLoadError.Describe(new WorkbookNotSupportedException("対応形式は .xlsx のみです。")), Is.EqualTo("対応形式は .xlsx のみです。"));
        Assert.That(WorkbookLoadError.Describe(new FileNotFoundException("Could not find file")), Does.Contain("見つかりません"));
        Assert.That(WorkbookLoadError.Describe(new UnauthorizedAccessException("Access denied")), Does.Contain("権限"));
        Assert.That(WorkbookLoadError.Describe(new InvalidDataException("End of Central Directory")), Does.Contain("壊れている"));
        // Unknown failures keep the original text as a detail for troubleshooting.
        var unknown = WorkbookLoadError.Describe(new InvalidOperationException("boom"));
        Assert.That(unknown, Does.Contain("予期しない"));
        Assert.That(unknown, Does.Contain("boom"));
        Assert.That(WorkbookLoadError.IsUnexpected(new InvalidOperationException()), Is.True);
        Assert.That(WorkbookLoadError.IsUnexpected(new IOException()), Is.True);
        Assert.That(WorkbookLoadError.IsUnexpected(new FileNotFoundException()), Is.False);
        Assert.That(WorkbookLoadError.IsUnexpected(WorkbookNotSupportedException.Corrupt()), Is.False);
    }

    [Test]
    public async Task WorkbookActionsFollowReadinessAndBusyState()
    {
        var view = new FakeView();
        var state = CreateState();
        Assert.That(state.CanOpenWorkbook, Is.False);
        Assert.That(state.Drop.CueText, Is.EqualTo("ここに Excel ブックをドロップ"));
        Assert.That(state.WindowTitle, Does.StartWith("CellTrace "));

        await state.AttachViewAsync(view);
        Assert.That(state.CanOpenWorkbook, Is.True);
        Assert.That(state.CanExportReport, Is.False);
        Assert.That(state.CanReload, Is.False);

        view.Block = true;
        var opening = state.OpenAsync(Workbook("売上.xlsx"));
        Assert.That(state.IsBusy, Is.True);
        Assert.That(state.IsLoadingWorkbook, Is.True);
        Assert.That(state.CanOpenWorkbook, Is.False);
        Assert.That(state.CancelLoadingCommand.CanExecute(null), Is.True);
        view.Release();
        await opening;

        Assert.That(state.IsLoadingWorkbook, Is.False);
        Assert.That(state.CancelLoadingCommand.CanExecute(null), Is.False);
        Assert.That(state.CanExportReport, Is.True);
        Assert.That(state.CanReload, Is.True);
        Assert.That(state.WorkbookName, Is.EqualTo("売上.xlsx"));
        Assert.That(state.WindowTitle, Is.EqualTo("売上.xlsx - CellTrace " + AppInfo.Version));
        Assert.That(state.Drop.CueText, Does.Contain("切り替え"));
    }

    [Test]
    public async Task OpenBeforeTheViewIsReadyWaitsAndOpensTheLatestRequest()
    {
        var view = new FakeView();
        var state = CreateState();
        await state.OpenAsync(Workbook("古い.xlsx"));
        await state.OpenAsync(Workbook("起動時.xlsx"));
        Assert.That(state.Workbook, Is.Null);

        await state.AttachViewAsync(view);
        Assert.That(Enumerable.Single(view.Shown).FileName, Is.EqualTo("起動時.xlsx"));
        Assert.That(state.Status, Is.EqualTo("読み取り専用 · 再計算なし"));
        Assert.That(state.HasLoadError, Is.False);
    }

    [Test]
    // On the UI thread, the requests below run before the cancelled load's continuation; reproduce that order.
    public void OpenWhileLoadingSwitchesToTheNewerWorkbook() => SingleThreadedContext.Run(async () =>
    {
        var view = new FakeView { Block = true };
        var state = CreateState();
        await state.AttachViewAsync(view);
        var first = state.OpenAsync(Workbook("一つ目.xlsx"));
        Assert.That(state.IsLoadingWorkbook, Is.True);
        // The read runs on the thread pool; only once the load waits in the view is it sure to stay blocked.
        await view.Showing;
        view.Block = false; // the first load stays blocked until it is cancelled

        await state.OpenAsync(Workbook("二つ目.xlsx"));
        await state.OpenAsync(Workbook("三つ目.xlsx")); // the latest request wins
        await first;

        Assert.That(state.Workbook?.FileName, Is.EqualTo("三つ目.xlsx"));
        Assert.That(view.Shown.Select(w => w.FileName), Is.EqualTo(["三つ目.xlsx"]));
        Assert.That(state.HasLoadError, Is.False);
        Assert.That(state.IsBusy, Is.False);
        Assert.That(state.Status, Is.EqualTo("読み取り専用 · 再計算なし"));
    });

    [Test]
    public async Task FailedLoadKeepsPreviousWorkbookExplainsTheCauseAndLogsOnlyTheUnexpected()
    {
        var reader = new FakeReader();
        var log = new ErrorLog(Path.Combine(_data.FullName, "logs", "test.log"));
        var state = CreateState(reader, log: log);
        await state.AttachViewAsync(new FakeView());
        await state.OpenAsync(Workbook("前.xlsx"));

        reader.Failure = new FileNotFoundException("Could not find file");
        await state.OpenAsync(Workbook("ない.xlsx"));
        Assert.That(state.Workbook?.FileName, Is.EqualTo("前.xlsx"));
        Assert.That(state.HasLoadError, Is.True);
        Assert.That(state.LoadError!.Title, Does.Contain("ない.xlsx"));
        Assert.That(state.Status, Does.Contain("見つかりません"));
        Assert.That(state.LoadError.IsLogged, Is.False);
        Assert.That(File.Exists(log.Path), Is.False);

        state.DismissLoadErrorCommand.Execute(null);
        Assert.That(state.HasLoadError, Is.False);
        Assert.That(state.Status, Is.EqualTo("読み取り専用 · 再計算なし"));

        reader.Failure = new InvalidOperationException("parser bug");
        await state.OpenAsync(Workbook("変.xlsx"));
        Assert.That(File.ReadAllText(log.Path), Does.Contain("parser bug"));
        // The banner offers the log only when something was written to it.
        Assert.That(state.LoadError!.IsLogged, Is.True);
        state.OpenErrorLogCommand.Execute(null);
        Assert.That(_revealed, Is.EqualTo([log.Path]));
    }

    [Test]
    public async Task CancelReturnsToPreviousWorkbookWithoutAnError()
    {
        var view = new FakeView();
        var state = CreateState();
        await state.AttachViewAsync(view);
        await state.OpenAsync(Workbook("前.xlsx"));

        view.Block = true;
        var opening = state.OpenAsync(Workbook("大きい.xlsx"));
        Assert.That(state.IsLoadingWorkbook, Is.True);
        state.CancelLoadingCommand.Execute(null);
        await opening;

        Assert.That(state.Workbook?.FileName, Is.EqualTo("前.xlsx"));
        Assert.That(state.HasLoadError, Is.False);
        Assert.That(state.Status, Does.Contain("中止"));
        Assert.That(state.IsBusy, Is.False);
    }

    [Test]
    public async Task RecentWorkbooksListOpenedFilesAndDropMissingOnes()
    {
        var reader = new FakeReader();
        var recent = new RecentWorkbooks(Path.Combine(_data.FullName, "recent.json"));
        var state = CreateState(reader, recent);
        await state.AttachViewAsync(new FakeView());
        var first = Workbook("一.xlsx");
        var second = Workbook("二.xlsx");

        await state.OpenAsync(first);
        await state.OpenAsync(second);
        await state.OpenSampleAsync();
        Assert.That(state.Recent.Paths, Is.EqualTo([second, first]));
        Assert.That(recent.Load(), Is.EqualTo([second, first]));

        reader.Failure = new FileNotFoundException();
        await state.OpenAsync(first);
        Assert.That(state.Recent.Paths, Is.EqualTo([second]));

        state.Recent.Clear();
        Assert.That(state.Recent.Paths, Is.Empty);
        Assert.That(recent.Load(), Is.Empty);
    }

    [Test]
    public async Task ChangedFileOffersReloadThatReadsTheSameFileAgain()
    {
        var reader = new FakeReader();
        var view = new FakeView();
        var state = CreateState(reader);
        await state.AttachViewAsync(view);
        var path = Workbook("売上.xlsx");
        await state.OpenAsync(path);
        Assert.That(Enumerable.Single(_watcher.Watched).Path, Is.EqualTo(path));
        Assert.That(state.IsWorkbookOutdated, Is.False);

        _watcher.Watched[0].Changed();
        Assert.That(state.IsWorkbookOutdated, Is.True);
        Assert.That(state.ReloadCommand.CanExecute(null), Is.True);
        await state.ReloadCommand.ExecuteAsync(null);

        Assert.That(view.Shown.Count, Is.EqualTo(2));
        Assert.That(reader.Paths, Is.EqualTo([path, path]));
        // Reading the same file again keeps the user's place; a different file starts at its first sheet.
        Assert.That(view.KeptPosition, Is.EqualTo([false, true]));
        Assert.That(state.IsWorkbookOutdated, Is.False);
        Assert.That(_watcher.Stopped.Count, Is.EqualTo(1)); // the first watcher was replaced

        // The bundled sample has no file to watch or reload.
        await state.OpenSampleAsync();
        Assert.That(view.KeptPosition[^1], Is.False);
        Assert.That(_watcher.Stopped.Count, Is.EqualTo(2));
        Assert.That(state.CanReload, Is.False);
        state.NotifyWorkbookFileChanged();
        Assert.That(state.IsWorkbookOutdated, Is.False);
    }

    [Test]
    public async Task SaveDuringInitialLoadMarksTheResultOutdated()
    {
        var view = new FakeView { Block = true };
        var state = CreateState();
        await state.AttachViewAsync(view);
        var path = Workbook("売上.xlsx");

        var opening = state.OpenAsync(path);
        var candidate = Enumerable.Single(_watcher.Watched);
        Assert.That(candidate.Path, Is.EqualTo(path));
        candidate.Changed();
        Assert.That(state.IsWorkbookOutdated, Is.False);

        view.Release();
        await opening;
        Assert.That(state.IsWorkbookOutdated, Is.True);
    }

    [Test]
    public async Task CancelKeepsThePreviousWatcherAndIgnoresTheCancelledWatchersCallbacks()
    {
        var view = new FakeView();
        var state = CreateState();
        await state.AttachViewAsync(view);
        await state.OpenAsync(Workbook("前.xlsx"));

        view.Block = true;
        var opening = state.OpenAsync(Workbook("後.xlsx"));
        var abandoned = _watcher.Watched[1];
        state.CancelLoadingCommand.Execute(null);
        await opening;

        abandoned.Changed();
        Assert.That(state.IsWorkbookOutdated, Is.False);
        Assert.That(_watcher.Stopped.Count, Is.EqualTo(1));

        _watcher.Watched[0].Changed();
        Assert.That(state.IsWorkbookOutdated, Is.True);
    }

    [Test]
    public async Task ReloadTracksSavesDuringTheReadAndIgnoresCallbacksFromReplacedWatchers()
    {
        var view = new FakeView();
        var state = CreateState();
        await state.AttachViewAsync(view);
        await state.OpenAsync(Workbook("前.xlsx"));

        view.Block = true;
        var reloading = state.ReloadCommand.ExecuteAsync(null);
        _watcher.Watched[1].Changed();
        view.Release();
        await reloading;
        Assert.That(state.IsWorkbookOutdated, Is.True);

        await state.OpenAsync(Workbook("後.xlsx"));
        Assert.That(state.IsWorkbookOutdated, Is.False);
        _watcher.Watched[0].Changed();
        _watcher.Watched[1].Changed();
        Assert.That(state.IsWorkbookOutdated, Is.False);
        _watcher.Watched[2].Changed();
        Assert.That(state.IsWorkbookOutdated, Is.True);
    }

    [Test]
    public async Task SheetSwitchingGoesThroughTheViewAndReportsFailure()
    {
        var view = new FakeView();
        var state = CreateState();
        await state.AttachViewAsync(view);
        Assert.That(await state.SwitchSheetAsync(1), Is.False); // nothing open yet
        await state.OpenAsync(Workbook("売上.xlsx"));

        Assert.That(await state.SwitchSheetAsync(-1), Is.True);
        Assert.That(view.Steps, Is.EqualTo([-1]));
        view.SwitchFailure = new WorkbookViewException(new InvalidOperationException());
        Assert.That(await state.SwitchSheetAsync(1), Is.False);
        Assert.That(state.Status, Is.EqualTo("シートを切り替えられませんでした。"));
    }

    [Test]
    public async Task ExportReportsSuccessAndFailureInStatus()
    {
        var writer = new FakeWriter();
        var state = CreateState(writer: writer, log: new ErrorLog(Path.Combine(_data.FullName, "export.log")));
        await state.AttachViewAsync(new FakeView());
        await state.OpenAsync(Workbook("売上.xlsx"));

        await state.ReportExport.ExportAsync(@"C:\out\売上-CellTrace.html", new WorkbookReportOptions(), state.Workbook!);
        Assert.That(writer.Path, Is.EqualTo(@"C:\out\売上-CellTrace.html"));
        Assert.That(state.Status, Is.EqualTo("HTMLを保存しました: 売上-CellTrace.html"));

        writer.Failure = new InvalidOperationException("disk gone");
        await state.ReportExport.ExportAsync(@"C:\out\again.html", new WorkbookReportOptions(), state.Workbook!);
        Assert.That(state.Status, Is.EqualTo("HTMLを保存できませんでした: disk gone"));
        Assert.That(state.IsBusy, Is.False);
    }

    [Test]
    public async Task OpenCommandAsksForAWorkbookStartingInTheCurrentFolder()
    {
        var dialogs = new FakeDialogs();
        var state = CreateState(dialogs: dialogs);
        Assert.That(state.OpenCommand.CanExecute(null), Is.False); // the view is not ready yet
        await state.AttachViewAsync(new FakeView());

        await state.OpenCommand.ExecuteAsync(null); // cancelled
        Assert.That(state.Workbook, Is.Null);

        dialogs.Workbook = Workbook("売上.xlsx");
        await state.OpenCommand.ExecuteAsync(null);
        Assert.That(state.Workbook?.FileName, Is.EqualTo("売上.xlsx"));

        dialogs.Workbook = null;
        await state.OpenCommand.ExecuteAsync(null);
        Assert.That(dialogs.InitialDirectories, Is.EqualTo([null, null, _data.FullName]));
    }

    [Test]
    public async Task ExportCommandAsksForOptionsThenAPathAndStopsWhenEitherIsCancelled()
    {
        var writer = new FakeWriter();
        var dialogs = new FakeDialogs();
        var state = CreateState(writer: writer, dialogs: dialogs);
        var view = new FakeView { Selected = new("Sheet1", "B3") };
        await state.AttachViewAsync(view);
        Assert.That(state.ReportExport.ExportCommand.CanExecute(null), Is.False); // nothing open yet
        await state.OpenAsync(Workbook("売上.xlsx"));
        Assert.That(state.ReportExport.ExportCommand.CanExecute(null), Is.True);

        await state.ReportExport.ExportCommand.ExecuteAsync(null); // options cancelled
        Assert.That(dialogs.SuggestedNames, Is.Empty);
        Assert.That(dialogs.OfferedCell, Is.EqualTo(new ReportStartCell("Sheet1", "B3")), "the selected cell is offered to open on");

        dialogs.Options = new WorkbookReportOptions(WorkbookReportScope.AllSheets);
        await state.ReportExport.ExportCommand.ExecuteAsync(null); // path cancelled
        Assert.That(dialogs.SuggestedNames, Is.EqualTo(["売上-CellTrace-Viewer.html"]));
        Assert.That(writer.Path, Is.Null);

        dialogs.ReportPath = @"C:\out\売上.html";
        await state.ReportExport.ExportCommand.ExecuteAsync(null);
        Assert.That(writer.Path, Is.EqualTo(@"C:\out\売上.html"));
        Assert.That(writer.Options?.Scope, Is.EqualTo(WorkbookReportScope.AllSheets));
    }

    [Test]
    public async Task ExportBusyStateBlocksOtherWorkbookActions()
    {
        using var started = new ManualResetEventSlim();
        using var release = new ManualResetEventSlim();
        var writer = new FakeWriter { Started = started, Continue = release };
        var state = CreateState(writer: writer);
        await state.AttachViewAsync(new FakeView());
        await state.OpenAsync(Workbook("売上.xlsx"));

        var exporting = state.ReportExport.ExportAsync(@"C:\out\売上.html", new WorkbookReportOptions(), state.Workbook!);
        try
        {
            Assert.That(started.Wait(TimeSpan.FromSeconds(5)), Is.True);
            Assert.That(state.IsBusy, Is.True);
            Assert.That(state.CanOpenWorkbook, Is.False);
            Assert.That(state.ReportExport.ExportCommand.CanExecute(null), Is.False);
        }
        finally
        {
            release.Set();
        }
        await exporting;
        Assert.That(state.IsBusy, Is.False);
        Assert.That(state.CanOpenWorkbook, Is.True);
    }

    [Test]
    public async Task RecentCommandsOpenAndClearTheList()
    {
        var state = CreateState();
        await state.AttachViewAsync(new FakeView());
        var path = Workbook("一.xlsx");
        await state.OpenAsync(path);
        await state.OpenSampleCommand.ExecuteAsync(null);

        var entry = Enumerable.Single(state.Recent.Entries);
        Assert.That(entry.FileName, Is.EqualTo("一.xlsx"));
        Assert.That(entry.Folder, Is.EqualTo(_data.Name));
        Assert.That(new RecentWorkbookEntry(@"C:\一.xlsx").Folder, Is.EqualTo(@"C:\"));

        await state.OpenRecentCommand.ExecuteAsync(entry.Path);
        Assert.That(state.WorkbookPath, Is.EqualTo(path));

        state.Recent.ClearCommand.Execute(null);
        Assert.That(state.Recent.Entries, Is.Empty);
    }

    [Test]
    public async Task DropShowsTheCueOnlyForOneSupportedWorkbook()
    {
        var state = CreateState();
        var path = Workbook("売上.xlsx");
        Assert.That(state.Drop.PreviewDrop([path]), Is.False); // the view is not ready yet
        await state.AttachViewAsync(new FakeView());

        Assert.That(state.Drop.PreviewDrop([path]), Is.True);
        Assert.That(state.Drop.IsCueVisible, Is.True);
        state.Drop.CancelDrop();
        Assert.That(state.Drop.IsCueVisible, Is.False);
        Assert.That(state.Drop.PreviewDrop([path, Workbook("二.xlsx")]), Is.False);
        Assert.That(state.Drop.PreviewDrop([Workbook("メモ.txt")]), Is.False);
        Assert.That(state.Drop.PreviewDrop(null), Is.False);

        await state.Drop.DropAsync([Workbook("メモ.txt")]);
        Assert.That(state.Status, Does.Contain("1つ選んでください"));
        Assert.That(state.Workbook, Is.Null);

        state.Drop.PreviewDrop([path]);
        await state.Drop.DropAsync([path]);
        Assert.That(state.Drop.IsCueVisible, Is.False);
        Assert.That(state.Workbook?.FileName, Is.EqualTo("売上.xlsx"));
    }

    private string Workbook(string name) => Path.Combine(_data.FullName, name);

    private MainWindowViewModel CreateState(FakeReader? reader = null, RecentWorkbooks? recent = null,
        FakeWriter? writer = null, ErrorLog? log = null, FakeDialogs? dialogs = null) =>
        new(new OpenWorkbook(reader ?? new FakeReader()),
            new ExportWorkbookReport(writer ?? new FakeWriter(), new ReviewWorkbook(new NoReview())),
            recent ?? new RecentWorkbooks(Path.Combine(_data.FullName, "recent-" + Guid.NewGuid() + ".json")),
            _watcher,
            log ?? new ErrorLog(Path.Combine(_data.FullName, "unused.log")),
            new FakeExplorer(_revealed),
            new EmbeddedSampleWorkbook(),
            dialogs);

    private sealed class FakeExplorer(List<string> revealed) : IFileExplorer
    {
        public void Reveal(string path) => revealed.Add(path);
    }

    private sealed class FakeDialogs : IWorkbookDialogs
    {
        public string? Workbook { get; set; }
        public WorkbookReportOptions? Options { get; set; }
        public string? ReportPath { get; set; }
        public List<string?> InitialDirectories { get; } = [];
        public List<string> SuggestedNames { get; } = [];

        public string? PickWorkbook(string? initialDirectory)
        {
            InitialDirectories.Add(initialDirectory);
            return Workbook;
        }

        public ReportStartCell? OfferedCell { get; private set; }

        public WorkbookReportOptions? AskReportOptions(WorkbookSnapshot workbook, ReportStartCell? selectedCell)
        {
            OfferedCell = selectedCell;
            return Options;
        }

        public string? PickReportPath(string suggestedFileName)
        {
            SuggestedNames.Add(suggestedFileName);
            return ReportPath;
        }
    }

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
        private TaskCompletionSource _release = new(TaskCreationOptions.RunContinuationsAsynchronously);
        private readonly TaskCompletionSource _showing = new(TaskCreationOptions.RunContinuationsAsynchronously);
        public List<WorkbookSnapshot> Shown { get; } = [];
        public List<bool> KeptPosition { get; } = [];
        public List<int> Steps { get; } = [];
        public bool Block { get; set; }
        public Exception? SwitchFailure { get; set; }

        /// <summary>Completes when a workbook first reaches the view.</summary>
        public Task Showing => _showing.Task;

        public void Release()
        {
            Block = false;
            _release.TrySetResult();
            _release = new(TaskCreationOptions.RunContinuationsAsynchronously);
        }

        public async Task ShowWorkbookAsync(WorkbookSnapshot workbook, Action<int, int>? progress, bool keepPosition,
            CancellationToken cancellationToken)
        {
            // Decide before signalling, so a test that reacts to Showing cannot unblock this call.
            var blocked = Block ? _release.Task : null;
            _showing.TrySetResult();
            progress?.Invoke(0, 1);
            KeptPosition.Add(keepPosition);
            if (blocked is not null)
                await blocked.WaitAsync(cancellationToken);
            Shown.Add(workbook);
        }

        public ReportStartCell? Selected { get; set; }

        public Task<ReportStartCell?> SelectedCellAsync() => Task.FromResult(Selected);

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
        public WorkbookReportOptions? Options { get; private set; }
        public Exception? Failure { get; set; }
        public ManualResetEventSlim? Started { get; init; }
        public ManualResetEventSlim? Continue { get; init; }

        public void Write(string path, WorkbookSnapshot workbook, WorkbookReportOptions options)
        {
            Started?.Set();
            if (Continue is { } continuation && !continuation.Wait(TimeSpan.FromSeconds(10)))
                throw new TimeoutException("The test did not release the report writer.");
            if (Failure is not null)
                throw Failure;
            Path = path;
            Options = options;
        }
    }

    private sealed class NoReview : IFormulaReview
    {
        public FormulaReviewFinding[] Find(SheetSnapshot sheet) => [];
    }
}
