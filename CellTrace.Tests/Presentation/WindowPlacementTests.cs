using System.IO;
using CellTrace.Presentation;
using NUnit.Framework;

namespace CellTrace.Tests.Presentation;

public sealed class WindowPlacementTests
{
    [Test]
    public void KeepsBoundsThatAreStillOnScreen()
    {
        var saved = new WindowPlacement(100, 80, 1400, 900, Maximized: true);
        Assert.That(saved.FitTo(0, 0, 1920, 1080, 750, 560), Is.EqualTo(saved));
        // A smaller desktop shrinks the window instead of letting it overflow.
        Assert.That(saved.FitTo(0, 0, 1280, 720, 750, 560), Is.EqualTo(saved with { Width = 1280, Height = 720 }));
    }

    [TestCase(2500, 80)]   // on a monitor that is no longer connected
    [TestCase(100, -400)]  // title bar above the desktop
    [TestCase(-1350, 80)]  // all but a sliver to the left
    public void DropsBoundsThatWouldBeUnreachable(double left, double top) =>
        Assert.That(new WindowPlacement(left, top, 1400, 900, false).FitTo(0, 0, 1920, 1080, 750, 560), Is.Null);

    [Test]
    public void DropsBoundsSmallerThanTheWindowAllowsOrInvalid()
    {
        Assert.That(new WindowPlacement(0, 0, 300, 900, false).FitTo(0, 0, 1920, 1080, 750, 560), Is.Null);
        Assert.That(new WindowPlacement(double.NaN, 0, 1400, 900, false).FitTo(0, 0, 1920, 1080, 750, 560), Is.Null);
    }

    [Test]
    public void RoundTripsThroughFileAndIgnoresDamage()
    {
        var directory = Directory.CreateTempSubdirectory("CellTrace-placement-");
        var path = Path.Combine(directory.FullName, "sub", "window.json");
        try
        {
            Assert.That(WindowPlacement.Load(path), Is.Null);
            var saved = new WindowPlacement(10, 20, 1300, 850, false);
            saved.Save(path);
            Assert.That(WindowPlacement.Load(path), Is.EqualTo(saved));

            File.WriteAllText(path, "{ not json");
            Assert.That(WindowPlacement.Load(path), Is.Null);
        }
        finally
        {
            directory.Delete(recursive: true);
        }
    }
}
