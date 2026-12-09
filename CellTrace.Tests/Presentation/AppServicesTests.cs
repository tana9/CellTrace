using System.IO;
using CellTrace.Presentation;
using Xunit;

namespace CellTrace.Tests.Presentation;

public sealed class AppServicesTests
{
    [Fact]
    public void RecentWorkbooksKeepNewestFirstWithoutDuplicatesUpToCapacity()
    {
        var directory = Directory.CreateTempSubdirectory("CellTrace-recent-");
        try
        {
            var recent = new RecentWorkbooks(Path.Combine(directory.FullName, "recent.json"));
            Assert.Empty(recent.Load());
            for (var i = 0; i < RecentWorkbooks.Capacity + 2; i++)
                recent.Add($@"C:\data\{i}.xlsx");
            recent.Add(@"C:\DATA\3.XLSX"); // same file, different case
            var list = recent.Load();
            Assert.Equal(RecentWorkbooks.Capacity, list.Count);
            Assert.Equal(@"C:\DATA\3.XLSX", list[0]);
            Assert.Single(list, p => p.Equals(@"C:\data\3.xlsx", StringComparison.OrdinalIgnoreCase));
            Assert.DoesNotContain(@"C:\data\0.xlsx", list);

            File.WriteAllText(Path.Combine(directory.FullName, "recent.json"), """["relative.xlsx", "C:\\ok.xlsx", "" ]""");
            Assert.Equal([@"C:\ok.xlsx"], recent.Load());
            File.WriteAllText(Path.Combine(directory.FullName, "recent.json"), "{ damaged");
            Assert.Empty(recent.Load());
        }
        finally
        {
            directory.Delete(recursive: true);
        }
    }

    [Fact]
    public async Task SecondLaunchHandsItsPathToTheFirst()
    {
        var scope = "test-" + Guid.NewGuid();
        using var first = SingleInstance.Start(scope);
        Assert.True(first.IsPrimary);
        var received = new TaskCompletionSource<string>(TaskCreationOptions.RunContinuationsAsynchronously);
        first.Listen(path => received.TrySetResult(path));

        var sent = await Task.Run(() =>
        {
            using var second = SingleInstance.Start(scope);
            return (second.IsPrimary, second.TrySendToPrimary(@"C:\data\売上.xlsx"));
        });
        Assert.Equal((false, true), sent);
        Assert.Equal(@"C:\data\売上.xlsx", await received.Task.WaitAsync(TimeSpan.FromSeconds(10)));
    }

    [Fact]
    public async Task LaunchWithoutAListeningWindowRunsOnItsOwn()
    {
        var scope = "test-" + Guid.NewGuid();
        var result = await Task.Run(() =>
        {
            using var only = SingleInstance.Start(scope);
            return (only.IsPrimary, only.TrySendToPrimary("x", TimeSpan.FromMilliseconds(200)));
        });
        Assert.Equal((true, false), result);
    }

    [Fact]
    public void FileWatcherReportsSavesAndIgnoresOtherFiles()
    {
        var directory = Directory.CreateTempSubdirectory("CellTrace-watch-");
        try
        {
            var path = Path.Combine(directory.FullName, "book.xlsx");
            File.WriteAllText(path, "a");
            using var changed = new ManualResetEventSlim();
            using (WorkbookFileWatcher.Watch(path, changed.Set))
            {
                File.WriteAllText(Path.Combine(directory.FullName, "other.xlsx"), "b");
                Assert.False(changed.Wait(300));
                // Excel saves through a temporary file renamed over the original.
                var temp = Path.Combine(directory.FullName, "ABC123");
                File.WriteAllText(temp, "c");
                File.Move(temp, path, overwrite: true);
                Assert.True(changed.Wait(5000));
            }

            // A folder that cannot be watched gives a harmless handle.
            WorkbookFileWatcher.Watch(Path.Combine(directory.FullName, "missing", "book.xlsx"), () => { }).Dispose();
        }
        finally
        {
            directory.Delete(recursive: true);
        }
    }
}
