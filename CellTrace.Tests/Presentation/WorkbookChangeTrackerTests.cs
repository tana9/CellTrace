using CellTrace.Presentation.ViewModels;
using NUnit.Framework;

namespace CellTrace.Tests.Presentation;

public sealed class WorkbookChangeTrackerTests
{
    private readonly List<(string Path, Action Changed)> _watched = [];
    private readonly List<string> _stopped = [];
    private int _notices;

    [Test]
    public void OnlyTheShownWorkbooksSavesAreReported()
    {
        using var tracker = CreateTracker();
        var first = tracker.Watch("一.xlsx");
        _watched[0].Changed(); // saved while it is being read
        Assert.That(_notices, Is.EqualTo(0));
        Assert.That(tracker.Show(first), Is.True);

        _watched[0].Changed();
        Assert.That(_notices, Is.EqualTo(1));

        var second = tracker.Watch("二.xlsx");
        Assert.That(tracker.Show(second), Is.False);
        Assert.That(_stopped, Is.EqualTo(["一.xlsx"]));
        _watched[0].Changed(); // a notice queued before the first watch stopped
        Assert.That(_notices, Is.EqualTo(1));
    }

    [Test]
    public void AFailedLoadKeepsWatchingTheShownWorkbook()
    {
        using var tracker = CreateTracker();
        tracker.Show(tracker.Watch("一.xlsx"));

        tracker.Watch("壊れた.xlsx").Dispose();
        _watched[1].Changed();
        Assert.That(_notices, Is.EqualTo(0));
        _watched[0].Changed();
        Assert.That(_notices, Is.EqualTo(1));
    }

    [Test]
    public void AWorkbookWithoutAFileStopsTheWatchAndDisposingStopsTheRest()
    {
        var tracker = CreateTracker();
        tracker.Show(tracker.Watch("一.xlsx"));
        Assert.That(tracker.Show(null), Is.False); // the bundled sample
        Assert.That(_stopped, Is.EqualTo(["一.xlsx"]));

        tracker.Show(tracker.Watch("二.xlsx"));
        tracker.Dispose();
        Assert.That(_stopped, Is.EqualTo(["一.xlsx", "二.xlsx"]));
    }

    private WorkbookChangeTracker CreateTracker() => new((path, changed) =>
    {
        _watched.Add((path, changed));
        return new Disposable(() => _stopped.Add(path));
    }, () => _notices++);

    private sealed class Disposable(Action dispose) : IDisposable
    {
        public void Dispose() => dispose();
    }
}
