using CellTrace.Presentation.ViewModels;
using NUnit.Framework;

namespace CellTrace.Tests.Presentation;

public sealed class WorkbookChangeTrackerTests
{
    private readonly RecordingFileWatcher _watcher = new();
    private int _notices;

    [Test]
    public void OnlyTheShownWorkbooksSavesAreReported()
    {
        using var tracker = CreateTracker();
        var first = tracker.Watch("一.xlsx");
        _watcher.Watched[0].Changed(); // saved while it is being read
        Assert.That(_notices, Is.EqualTo(0));
        Assert.That(tracker.Show(first), Is.True);

        _watcher.Watched[0].Changed();
        Assert.That(_notices, Is.EqualTo(1));

        var second = tracker.Watch("二.xlsx");
        Assert.That(tracker.Show(second), Is.False);
        Assert.That(_watcher.Stopped, Is.EqualTo(["一.xlsx"]));
        _watcher.Watched[0].Changed(); // a notice queued before the first watch stopped
        Assert.That(_notices, Is.EqualTo(1));
    }

    [Test]
    public void AFailedLoadKeepsWatchingTheShownWorkbook()
    {
        using var tracker = CreateTracker();
        tracker.Show(tracker.Watch("一.xlsx"));

        tracker.Watch("壊れた.xlsx").Dispose();
        _watcher.Watched[1].Changed();
        Assert.That(_notices, Is.EqualTo(0));
        _watcher.Watched[0].Changed();
        Assert.That(_notices, Is.EqualTo(1));
    }

    [Test]
    public void AWorkbookWithoutAFileStopsTheWatchAndDisposingStopsTheRest()
    {
        var tracker = CreateTracker();
        tracker.Show(tracker.Watch("一.xlsx"));
        Assert.That(tracker.Show(null), Is.False); // the bundled sample
        Assert.That(_watcher.Stopped, Is.EqualTo(["一.xlsx"]));

        tracker.Show(tracker.Watch("二.xlsx"));
        tracker.Dispose();
        Assert.That(_watcher.Stopped, Is.EqualTo(["一.xlsx", "二.xlsx"]));
    }

    [Test]
    public void ASaveWhoseNoticeHasNotArrivedIsFoundByTheFileStamp()
    {
        using var tracker = CreateTracker();
        _watcher.Stamps["一.xlsx"] = "1:100";
        var first = tracker.Watch("一.xlsx");
        _watcher.Stamps["一.xlsx"] = "2:120"; // saved while being read; the notice is still queued, or never comes
        Assert.That(tracker.Show(first), Is.True);

        var second = tracker.Watch("一.xlsx");
        Assert.That(tracker.Show(second), Is.False, "unchanged since it was read");
    }

    private WorkbookChangeTracker CreateTracker() => new(_watcher, () => _notices++);
}
