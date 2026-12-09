using System.IO;
using System.IO.Pipes;
using CellTrace.Application.Desktop;
using CellTrace.Infrastructure.Desktop;
using NUnit.Framework;

namespace CellTrace.Tests.Infrastructure;

public sealed class DesktopServicesTests
{
    [Test]
    public void ErrorLogAppendsEntriesAndKeepsOnePreviousFile()
    {
        var directory = Directory.CreateTempSubdirectory("CellTrace-log-");
        try
        {
            var log = new ErrorLog(Path.Combine(directory.FullName, "logs", "celltrace.log"));
            log.Write("テスト", new InvalidOperationException("first"));
            var text = File.ReadAllText(log.Path);
            Assert.That(text, Does.Contain("テスト"));
            Assert.That(text, Does.Contain("first"));
            Assert.That(text, Does.Contain(AppInfo.FullVersion));

            File.WriteAllText(log.Path, new string('x', (int)ErrorLog.MaximumBytes + 1));
            log.Write("テスト", new InvalidOperationException("second"));
            Assert.That(File.ReadAllText(log.Path), Does.Contain("second"));
            Assert.That(File.ReadAllText(log.Path + ".old"), Does.Not.Contain("second"));
        }
        finally
        {
            directory.Delete(recursive: true);
        }
    }

    [Test]
    public void RecentWorkbooksKeepNewestFirstWithoutDuplicatesUpToCapacity()
    {
        var directory = Directory.CreateTempSubdirectory("CellTrace-recent-");
        try
        {
            var recent = new RecentWorkbooks(Path.Combine(directory.FullName, "recent.json"));
            Assert.That(recent.Load(), Is.Empty);
            for (var i = 0; i < RecentWorkbooks.Capacity + 2; i++)
                recent.Add($@"C:\data\{i}.xlsx");
            recent.Add(@"C:\DATA\3.XLSX"); // same file, different case
            var list = recent.Load();
            Assert.That(list.Count, Is.EqualTo(RecentWorkbooks.Capacity));
            Assert.That(list[0], Is.EqualTo(@"C:\DATA\3.XLSX"));
            Assert.That(list.Count(p => p.Equals(@"C:\data\3.xlsx", StringComparison.OrdinalIgnoreCase)), Is.EqualTo(1));
            Assert.That(list, Does.Not.Contain(@"C:\data\0.xlsx"));

            File.WriteAllText(Path.Combine(directory.FullName, "recent.json"), """["relative.xlsx", "C:\\ok.xlsx", "" ]""");
            Assert.That(recent.Load(), Is.EqualTo([@"C:\ok.xlsx"]));
            File.WriteAllText(Path.Combine(directory.FullName, "recent.json"), "{ damaged");
            Assert.That(recent.Load(), Is.Empty);
        }
        finally
        {
            directory.Delete(recursive: true);
        }
    }

    [Test]
    public void OnlyOneInstanceOwnsTheScopeUntilAllHandlesClose()
    {
        var scope = "test-" + Guid.NewGuid();
        using (var first = SingleInstance.Start(scope))
        using (var second = SingleInstance.Start(scope))
        {
            Assert.That(first.IsPrimary, Is.True);
            Assert.That(second.IsPrimary, Is.False);
            Assert.Throws<InvalidOperationException>(() => second.Listen(_ => { }));
        }

        using var replacement = SingleInstance.Start(scope);
        Assert.That(replacement.IsPrimary, Is.True);
    }

    [Test]
    public async Task SecondLaunchHandsItsPathToTheFirst()
    {
        await RequireSameUserPipeAsync();
        var scope = "test-" + Guid.NewGuid();
        using var first = SingleInstance.Start(scope);
        Assert.That(first.IsPrimary, Is.True);
        var received = new TaskCompletionSource<string>(TaskCreationOptions.RunContinuationsAsynchronously);
        first.Listen(path => received.TrySetResult(path));

        var sent = await Task.Run(() =>
        {
            using var second = SingleInstance.Start(scope);
            return (second.IsPrimary, second.TrySendToPrimary(@"C:\data\売上.xlsx"));
        });
        Assert.That(sent, Is.EqualTo((false, true)));
        Assert.That(await received.Task.WaitAsync(TimeSpan.FromSeconds(10)), Is.EqualTo(@"C:\data\売上.xlsx"));
    }

    // Probe a separate pipe: a failure in CellTrace's own handshake must still fail the test.
    private static async Task RequireSameUserPipeAsync()
    {
        var name = "CellTrace-pipe-probe-" + Guid.NewGuid().ToString("N");
        try
        {
            await using var server = new NamedPipeServerStream(name, PipeDirection.In, 1,
                PipeTransmissionMode.Byte, PipeOptions.Asynchronous | PipeOptions.CurrentUserOnly);
            using var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(5));
            var accepted = server.WaitForConnectionAsync(timeout.Token);
            try
            {
                using var client = new NamedPipeClientStream(".", name, PipeDirection.Out, PipeOptions.CurrentUserOnly);
                client.Connect(TimeSpan.FromSeconds(5));
                await accepted;
            }
            finally
            {
                await timeout.CancelAsync();
                try { await accepted; }
                catch (OperationCanceledException) when (timeout.IsCancellationRequested) { }
            }
        }
        catch (UnauthorizedAccessException ex) when (ex.HResult == unchecked((int)0x80070005)
            && Environment.GetEnvironmentVariable("CELLTRACE_REQUIRE_PIPE_TEST") != "1")
        {
            Assert.Ignore("Windows denied access to a separate same-user named pipe (E_ACCESSDENIED). " +
                "Run outside the restricted environment; CI requires the real handoff test.");
        }
    }

    [Test]
    public async Task LaunchWithoutAListeningWindowRunsOnItsOwn()
    {
        var scope = "test-" + Guid.NewGuid();
        var result = await Task.Run(() =>
        {
            using var only = SingleInstance.Start(scope);
            return (only.IsPrimary, only.TrySendToPrimary("x", TimeSpan.FromMilliseconds(200)));
        });
        Assert.That(result, Is.EqualTo((true, false)));
    }

    [Test]
    public void FileWatcherReportsSavesAndIgnoresOtherFiles()
    {
        var directory = Directory.CreateTempSubdirectory("CellTrace-watch-");
        try
        {
            var path = Path.Combine(directory.FullName, "book.xlsx");
            File.WriteAllText(path, "a");
            using var changed = new ManualResetEventSlim();
            using (new WorkbookFileWatcher().Watch(path, changed.Set))
            {
                File.WriteAllText(Path.Combine(directory.FullName, "other.xlsx"), "b");
                Assert.That(changed.Wait(300), Is.False);
                // Excel saves through a temporary file renamed over the original.
                var temp = Path.Combine(directory.FullName, "ABC123");
                File.WriteAllText(temp, "c");
                File.Move(temp, path, overwrite: true);
                Assert.That(changed.Wait(5000), Is.True);
            }

            // A folder that cannot be watched gives a harmless handle.
            new WorkbookFileWatcher().Watch(Path.Combine(directory.FullName, "missing", "book.xlsx"), () => { }).Dispose();
        }
        finally
        {
            directory.Delete(recursive: true);
        }
    }
}
