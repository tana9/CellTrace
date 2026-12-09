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
        await Assert.ThrowsAsync<NotSupportedException>(() => new OpenWorkbook(reader).ExecuteAsync("example.csv", TestContext.Current.CancellationToken));
        Assert.False(reader.WasCalled);
    }

    [Fact]
    public async Task RejectsWorkbookWithoutSheets()
    {
        var reader = new StubReader();
        await Assert.ThrowsAsync<InvalidOperationException>(() => new OpenWorkbook(reader).ExecuteAsync("example.xlsx", TestContext.Current.CancellationToken));
        Assert.True(reader.WasCalled);
    }

    private sealed class StubReader : IWorkbookReader
    {
        public bool WasCalled { get; private set; }

        public WorkbookSnapshot Read(Func<Stream> openStream, string fileName) => Read(fileName);

        public WorkbookSnapshot Read(string path)
        {
            WasCalled = true;
            return new WorkbookSnapshot(path, [], []);
        }
    }
}