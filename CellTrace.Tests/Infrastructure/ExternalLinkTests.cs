using System.IO;
using CellTrace.Application.Workbooks;
using CellTrace.Domain.Workbooks;
using CellTrace.Infrastructure.Excel;
using CellTrace.Infrastructure.Reports;
using ClosedXML.Excel;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using NUnit.Framework;

namespace CellTrace.Tests.Infrastructure;

public sealed class ExternalLinkTests
{
    [Test]
    public async Task NamesAnotherWorkbooksCellsWithTheValuesKeptForThem()
    {
        var report = Path.Combine(Path.GetTempPath(), $"CellTrace-{Guid.NewGuid():N}.html");
        var filename = Path.Combine(Path.GetTempPath(), $"CellTrace-{Guid.NewGuid():N}.xlsx");
        try
        {
            using (var workbook = new XLWorkbook())
            {
                var sheet = workbook.AddWorksheet("集計");
                sheet.Cell("A1").FormulaA1 = "[1]Data!B3*2";
                sheet.Cell("A2").FormulaA1 = "SUM([1]Data!B3:B9,[2]X!A1)";
                sheet.Cell("A3").FormulaA1 = "IF([1]Data!C3=\"済\",[1]Data!$B$3,0)";
                workbook.SaveAs(filename);
            }
            AddExternalLink(filename);

            var read = new ClosedXmlWorkbookReader().Read(filename);
            var cells = read.Sheets[0].Cells.ToDictionary(c => c.Address);
            var single = cells["A1"].Analysis!.Externals!.Single();
            Assert.That((single.Book, single.Sheet, single.Address, single.Value), Is.EqualTo(("売上 2026.xlsx", "Data", "B3", "42")));
            Assert.That(cells["A1"].Analysis!.UnresolvedReferences, Is.EqualTo(new[] { "外部ブックの値は、このブックに保存されたものです（外部のファイルは開いていません）" }));
            var several = cells["A2"].Analysis!.Externals!;
            Assert.That(several.Select(x => (x.Book, x.Address, x.Value)),
                Is.EqualTo(new[] { ("売上 2026.xlsx", "B3:B9", (string?)null), ("[2]", "A1", null) }));

            // Where a value can stand in, the operand carries it with its type; a range is only named.
            Assert.That(single.ValueType, Is.EqualTo(CellValueType.Number));
            Assert.That(cells["A1"].Analysis!.Operands!.Select(o => (cells["A1"].Formula!.Substring(o.Start, o.Length), o.LinkOnly, o.External!.Value)),
                Is.EqualTo(new[] { ("[1]Data!B3", false, "42") }));
            Assert.That(cells["A2"].Analysis!.Operands!.Select(o => o.LinkOnly), Is.All.True);
            var compared = cells["A3"].Analysis!.Operands![0];
            Assert.That((compared.AcceptsText, compared.External!.Value, compared.External.ValueType), Is.EqualTo((true, "済", CellValueType.Text)));
            Assert.That(cells["A3"].Analysis!.Ifs![0].WhenTrue.Operands.Single().External!.Address, Is.EqualTo("B3"));

            // The range's values are sent once, without D3, which no range covers.
            var book = read.ExternalBooks!.Single();
            Assert.That((book.Number, book.Name, book.Folder), Is.EqualTo((1, "売上 2026.xlsx", @"C:\共有")));
            Assert.That(book.Sheets.Single().Cells.Select(c => (c.Address, c.Value, c.ValueType)), Is.EqualTo(new[]
            {
                ("B3", "42", CellValueType.Number), ("B4", "987654", CellValueType.Number), ("B5", "#N/A", CellValueType.Error)
            }));

            // A report names the file but says neither its folder nor the range's values.
            await new ExportWorkbookReport(new HtmlWorkbookReportWriter(), new ReviewWorkbook(new FormulaPatternReview()))
                .ExecuteAsync(report, read);
            var html = File.ReadAllText(report);
            Assert.That(html, Does.Contain("売上 2026.xlsx"));
            Assert.That(html, Does.Not.Contain("共有\""));
            Assert.That(html, Does.Not.Contain("987654"));
            Assert.That(html, Does.Contain("\"externalBooks\":[{\"number\":1,\"name\":\"売上 2026.xlsx\",\"sheets\":[]}]"));
        }
        finally
        {
            File.Delete(filename);
            File.Delete(report);
        }
    }

    [Test]
    public async Task TellsWhichWorkbooksAFormulaUsesAlsoWhereItsCellsAreNotFound()
    {
        var links = new Dictionary<int, ExternalWorkbookLink>
        {
            [1] = new("売上.xlsx", @"C:\共有", new Dictionary<string, IReadOnlyDictionary<string, ExternalCellValue>>())
        };
        var analyzer = new FormulaReferenceAnalyzer(["集計"],
            [new("単価", null, "=[1]Data!$B$3"), new("税率", null, "0.1")], externalBooks: links);
        int[]? Books(string formula) => analyzer.Analyze(formula, "集計").ExternalBooks;
        Assert.That(Books("=[1]Data!B3+[2]X!A1+[1]Data!B4"), Is.EqualTo([1, 2]));
        Assert.That(Books("=[1]!Rate*2"), Is.EqualTo([1]));
        Assert.That(Books("=SUM([2]!Sales[金額])"), Is.EqualTo([2]));
        Assert.That(Books("=単価*2"), Is.EqualTo([1]), "through a name of this workbook");
        Assert.That(Books("=A1*税率"), Is.Null);
        Assert.That(analyzer.Analyze("=[1]!Rate", "集計").UnresolvedReferences, Is.EqualTo(["外部ブック「売上.xlsx」の名前は未対応"]));
        Assert.That(analyzer.Analyze("=単価", "集計").UnresolvedReferences, Does.Contain("外部ブック「売上.xlsx」を参照する名前は未対応"));

        // A report names only the files its own sheets use.
        CellSnapshot Cell(string formula) => new("A1", formula, "1", CellValueType.Number, CellValueState.Cached, "", 0,
            Analysis: analyzer.Analyze(formula, "集計"));
        var workbook = new WorkbookSnapshot("a.xlsx",
            [new("集計", [Cell("=[1]Data!B3")], []), new("内部", [Cell("=[2]X!A1")], [])], [],
            ExternalBooks: [new(1, "売上.xlsx", @"C:\共有", []), new(2, "人事.xlsx", null, [])]);
        var report = Path.Combine(Path.GetTempPath(), $"CellTrace-{Guid.NewGuid():N}.html");
        try
        {
            await new ExportWorkbookReport(new HtmlWorkbookReportWriter(), new ReviewWorkbook(new FormulaPatternReview()))
                .ExecuteAsync(report, workbook, new(WorkbookReportScope.SelectedSheets, false, ["集計"]));
            var html = File.ReadAllText(report);
            Assert.That(html, Does.Contain("売上.xlsx"));
            Assert.That(html, Does.Not.Contain("人事.xlsx"));
        }
        finally
        {
            File.Delete(report);
        }
    }

    [TestCase("file:///C:/%E5%85%B1%E6%9C%89/a.xlsx", @"C:\共有", "a.xlsx")]
    [TestCase(@"file:///\\server\share\a.xlsx", @"\\server\share", "a.xlsx")]
    [TestCase("file://server/share/a.xlsx", @"\\server\share", "a.xlsx")]
    [TestCase("https://example.invalid/sites/x/a.xlsx", "https://example.invalid/sites/x", "a.xlsx")]
    [TestCase("a.xlsx", null, "a.xlsx")]
    [TestCase("file:///C:/folder/", @"C:\folder", "[1]")]
    public void SplitsALinksPathIntoItsFolderAndName(string path, string? folder, string name)
    {
        var filename = Path.Combine(Path.GetTempPath(), $"CellTrace-{Guid.NewGuid():N}.xlsx");
        try
        {
            using (var workbook = new XLWorkbook())
            {
                workbook.AddWorksheet("S").Cell("A1").FormulaA1 = "[1]Data!B3";
                workbook.SaveAs(filename);
            }
            AddExternalLink(filename, path);
            var book = new ClosedXmlWorkbookReader().Read(filename).ExternalBooks!.Single();
            Assert.That((book.Folder, book.Name), Is.EqualTo((folder, name)));
        }
        finally
        {
            File.Delete(filename);
        }
    }

    /// <summary>Links [1] to a file, 売上 2026.xlsx by default, keeping values for it as Excel does for what formulas use.</summary>
    internal static void AddExternalLink(string filename, string path = "file:///C:/%E5%85%B1%E6%9C%89/%E5%A3%B2%E4%B8%8A%202026.xlsx")
    {
        using var document = SpreadsheetDocument.Open(filename, true);
        var workbookPart = document.WorkbookPart!;
        var external = workbookPart.AddNewPart<ExternalWorkbookPart>("rIdExternal1");
        external.AddExternalRelationship(
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath",
            new Uri(path, UriKind.RelativeOrAbsolute), "rIdPath");
        external.ExternalLink = new ExternalLink(new ExternalBook(
            new SheetNames(new SheetName { Val = "Data" }),
            new SheetDataSet(new ExternalSheetData(
                new ExternalRow(
                    new ExternalCell(new Xstring("42")) { CellReference = "B3" },
                    new ExternalCell(new Xstring("済")) { CellReference = "C3", DataType = CellValues.String },
                    new ExternalCell(new Xstring("1")) { CellReference = "D3", DataType = CellValues.Boolean })
                { RowIndex = 3 },
                new ExternalRow(new ExternalCell(new Xstring("987654")) { CellReference = "B4" }) { RowIndex = 4 },
                new ExternalRow(new ExternalCell(new Xstring("#N/A")) { CellReference = "B5", DataType = CellValues.Error })
                { RowIndex = 5 })
            { SheetId = 0 }))
        { Id = "rIdPath" });
        var workbook = workbookPart.Workbook!;
        workbook.InsertAfter(new ExternalReferences(new ExternalReference { Id = "rIdExternal1" }), workbook.Sheets);
    }
}
