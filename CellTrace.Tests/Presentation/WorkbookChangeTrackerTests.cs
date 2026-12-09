using CellTrace.Presentation.ViewModels;
using NUnit.Framework;

namespace CellTrace.Tests.Presentation;

public sealed class WorkbookChangeTrackerTests
{
    private readonly List<(string Path, Action Changed)> watched = [];
    private readonly List<string> stopped = [];
    private int notices;

    [Test]
    public void OnlyTheShownWorkbooksSavesAreReported()
    {
        using var tracker = CreateTracker();
        var first = tracker.Watch("一.xlsx");
        watched[0].Changed(); // saved while it is being read
        Assert.That(notices, Is.EqualTo(0));
        Assert.That(tracker.Show(first), Is.True);

        watched[0].Changed();
        Assert.That(notices, Is.EqualTo(1));

        var second = tracker.Watch("二.xlsx");
        Assert.That(tracker.Show(second), Is.False);
        Assert.That(stopped, Is.EqualTo(new[] { "一.xlsx" }));
        watched[0].Changed(); // a notice queued before the first watch stopped
        Assert.That(notices, Is.EqualTo(1));
    }

    [Test]
    public void AFailedLoadKeepsWatchingTheShownWorkbook()
    {
        using var tracker = CreateTracker();
        tracker.Show(tracker.Watch("一.xlsx"));

        tracker.Watch("壊れた.xlsx").Dispose();
        watched[1].Changed();
        Assert.That(notices, Is.EqualTo(0));
        watched[0].Changed();
        Assert.That(notices, Is.EqualTo(1));
    }

    [Test]
    public void AWorkbookWithoutAFileStopsTheWatchAndDisposingStopsTheRest()
    {
        var tracker = CreateTracker();
        tracker.Show(tracker.Watch("一.xlsx"));
        Assert.That(tracker.Show(null), Is.False); // the bundled sample
        Assert.That(stopped, Is.EqualTo(new[] { "一.xlsx" }));

        tracker.Show(tracker.Watch("二.xlsx"));
        tracker.Dispose();
        Assert.That(stopped, Is.EqualTo(new[] { "一.xlsx", "二.xlsx" }));
    }

    private WorkbookChangeTracker CreateTracker() => new((path, changed) =>
    {
        watched.Add((path, changed));
        return new Disposable(() => stopped.Add(path));
    }, () => notices++);

    private sealed class Disposable(Action dispose) : IDisposable
    {
        public void Dispose() => dispose();
    }
}
