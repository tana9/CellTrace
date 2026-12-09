using System.IO;
using CellTrace.Presentation;
using Xunit;

namespace CellTrace.Tests.Presentation;

public sealed class WindowPlacementTests
{
    [Fact]
    public void KeepsBoundsThatAreStillOnScreen()
    {
        var saved = new WindowPlacement(100, 80, 1400, 900, Maximized: true);
        Assert.Equal(saved, saved.FitTo(0, 0, 1920, 1080, 750, 560));
        // A smaller desktop shrinks the window instead of letting it overflow.
        Assert.Equal(saved with { Width = 1280, Height = 720 }, saved.FitTo(0, 0, 1280, 720, 750, 560));
    }

    [Theory]
    [InlineData(2500, 80)]   // on a monitor that is no longer connected
    [InlineData(100, -400)]  // title bar above the desktop
    [InlineData(-1350, 80)]  // all but a sliver to the left
    public void DropsBoundsThatWouldBeUnreachable(double left, double top) =>
        Assert.Null(new WindowPlacement(left, top, 1400, 900, false).FitTo(0, 0, 1920, 1080, 750, 560));

    [Fact]
    public void DropsBoundsSmallerThanTheWindowAllowsOrInvalid()
    {
        Assert.Null(new WindowPlacement(0, 0, 300, 900, false).FitTo(0, 0, 1920, 1080, 750, 560));
        Assert.Null(new WindowPlacement(double.NaN, 0, 1400, 900, false).FitTo(0, 0, 1920, 1080, 750, 560));
    }

    [Fact]
    public void RoundTripsThroughFileAndIgnoresDamage()
    {
        var directory = Directory.CreateTempSubdirectory("CellTrace-placement-");
        var path = Path.Combine(directory.FullName, "sub", "window.json");
        try
        {
            Assert.Null(WindowPlacement.Load(path));
            var saved = new WindowPlacement(10, 20, 1300, 850, false);
            saved.Save(path);
            Assert.Equal(saved, WindowPlacement.Load(path));

            File.WriteAllText(path, "{ not json");
            Assert.Null(WindowPlacement.Load(path));
        }
        finally
        {
            directory.Delete(recursive: true);
        }
    }
}
