using System.IO;
using CellTrace.Application.Workbooks;
using CellTrace.Domain.Workbooks;
using Xunit;

namespace CellTrace.Tests.Application;

public sealed class OpenWorkbookTests
{
    [Fact]
    public async Task UnsupportedFileDoesNotReachReader()
    {
        var reader = new StubReader();
        await Assert.ThrowsAsync<WorkbookNotSupportedException>(() =>
            new OpenWorkbook(reader).ExecuteAsync("example.csv", TestContext.Current.CancellationToken));
        Assert.False(reader.WasCalled);
    }

    [Fact]
    public async Task RejectsWorkbookWithoutSheets()
    {
        var reader = new StubReader();
        await Assert.ThrowsAsync<WorkbookNotSupportedException>(() =>
            new OpenWorkbook(reader).ExecuteAsync("example.xlsx", TestContext.Current.CancellationToken));
        Assert.True(reader.WasCalled);
    }

    [Fact]
    public async Task PassesCancellationToReader()
    {
        using var cancel = new CancellationTokenSource();
        var reader = new StubReader { OnRead = token => { cancel.Cancel(); token.ThrowIfCancellationRequested(); } };
        await Assert.ThrowsAnyAsync<OperationCanceledException>(() =>
            new OpenWorkbook(reader).ExecuteAsync("example.xlsx", cancel.Token));
    }

    private sealed class StubReader : IWorkbookReader
    {
        public bool WasCalled { get; private set; }
        public Action<CancellationToken>? OnRead { get; init; }

        public WorkbookSnapshot Read(Func<Stream> openStream, string fileName, CancellationToken cancellationToken = default) =>
            Read(fileName, cancellationToken);

        public WorkbookSnapshot Read(string path, CancellationToken cancellationToken = default)
        {
            WasCalled = true;
            OnRead?.Invoke(cancellationToken);
            return new WorkbookSnapshot(path, [], []);
        }
    }
}
