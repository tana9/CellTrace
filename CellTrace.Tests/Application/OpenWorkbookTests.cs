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

    [Theory]
    [InlineData("book.xlsx", true)]
    [InlineData("BOOK.XLSM", true)]
    [InlineData("old.xls", false)]
    [InlineData("binary.xlsb", false)]
    [InlineData("template.xltx", false)]
    [InlineData("noextension", false)]
    public async Task AcceptsOnlyOpenXmlWorkbooks(string name, bool accepted)
    {
        var reader = new StubReader();
        var open = new OpenWorkbook(reader).ExecuteAsync(name, TestContext.Current.CancellationToken);
        var error = await Assert.ThrowsAsync<WorkbookNotSupportedException>(() => open);
        // An accepted name reaches the reader (and then fails only because the stub has no sheets).
        Assert.Equal(accepted, reader.WasCalled);
        if (!accepted)
            Assert.Equal("対応形式は .xlsx / .xlsm です。", error.Message);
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
