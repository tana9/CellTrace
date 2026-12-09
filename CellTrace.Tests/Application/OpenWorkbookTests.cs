using System.IO;
using CellTrace.Application.Workbooks;
using CellTrace.Domain.Workbooks;
using NUnit.Framework;

namespace CellTrace.Tests.Application;

public sealed class OpenWorkbookTests
{
    [Test]
    public async Task UnsupportedFileDoesNotReachReader()
    {
        var reader = new StubReader();
        await Assert.ThatAsync(() =>
            new OpenWorkbook(reader).ExecuteAsync("example.csv", TestContext.CurrentContext.CancellationToken), Throws.TypeOf<WorkbookNotSupportedException>());
        Assert.That(reader.WasCalled, Is.False);
    }

    [TestCase("book.xlsx", true)]
    [TestCase("BOOK.XLSM", true)]
    [TestCase("old.xls", false)]
    [TestCase("binary.xlsb", false)]
    [TestCase("template.xltx", false)]
    [TestCase("noextension", false)]
    public async Task AcceptsOnlyOpenXmlWorkbooks(string name, bool accepted)
    {
        var reader = new StubReader();
        var open = new OpenWorkbook(reader).ExecuteAsync(name, TestContext.CurrentContext.CancellationToken);
        var error = await Assert.ThrowsAsync<WorkbookNotSupportedException>(() => open);
        // An accepted name reaches the reader (and then fails only because the stub has no sheets).
        Assert.That(reader.WasCalled, Is.EqualTo(accepted));
        if (!accepted)
            Assert.That(error!.Message, Is.EqualTo("対応形式は .xlsx / .xlsm です。"));
    }

    [Test]
    public async Task RejectsWorkbookWithoutSheets()
    {
        var reader = new StubReader();
        await Assert.ThatAsync(() =>
            new OpenWorkbook(reader).ExecuteAsync("example.xlsx", TestContext.CurrentContext.CancellationToken), Throws.TypeOf<WorkbookNotSupportedException>());
        Assert.That(reader.WasCalled, Is.True);
    }

    [Test]
    public async Task PassesCancellationToReader()
    {
        using var cancel = new CancellationTokenSource();
        var reader = new StubReader { OnRead = token => { cancel.Cancel(); token.ThrowIfCancellationRequested(); } };
        await Assert.ThatAsync(() =>
            new OpenWorkbook(reader).ExecuteAsync("example.xlsx", cancel.Token), Throws.InstanceOf<OperationCanceledException>());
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
