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
    public void AnIfIsTestedAgainstTheValuesKeptForAnotherWorkbook()
    {
        var links = new Dictionary<int, ExternalWorkbookLink>
        {
            [1] = new("売上.xlsx", null, new Dictionary<string, IReadOnlyDictionary<string, ExternalCellValue>>
            {
                ["Data"] = new Dictionary<string, ExternalCellValue>
                {
                    ["A1"] = new("済\"み", CellValueType.Text),
                    ["A2"] = new("12.5", CellValueType.Number),
                    ["A3"] = new("#N/A", CellValueType.Error)
                }
            })
        };
        var analyzer = new FormulaReferenceAnalyzer(["集計"], [], externalBooks: links);
        IfAnalysis If(string formula) => analyzer.Analyze(formula, "集計").Ifs!.Single();
        var compared = If("=IF([1]Data!$A$1=\"済\",[1]Data!A2,[1]Data!A9)");
        Assert.That(compared.Test!.Values!.Select(v => v.Literal), Is.EqualTo(["\"済\"み", "\"済"]));
        Assert.That(compared.TrueValue!.Literal, Is.EqualTo("12.5"));
        Assert.That(compared.FalseValue, Is.Null, "no value was kept");
        Assert.That(If("=IF([1]Data!A3=1,1,2)").Test, Is.Null, "an error is not tested");
        Assert.That(If("=IF([1]Data!A1:A2=1,1,2)").Test, Is.Null, "nor is a range");
    }

    [Test]
    public void ANameForAnotherWorkbooksCellShowsTheCellAndItsKeptValue()
    {
        var links = new Dictionary<int, ExternalWorkbookLink>
        {
            [1] = new("売上.xlsx", null, new Dictionary<string, IReadOnlyDictionary<string, ExternalCellValue>>
            {
                ["Data"] = new Dictionary<string, ExternalCellValue>
                {
                    ["B3"] = new("120", CellValueType.Number),
                    ["C3"] = new("\"済\"", CellValueType.Text)
                }
            })
        };
        var analyzer = new FormulaReferenceAnalyzer(["集計"],
            [new("単価", null, "=[1]Data!$B$3"), new("状態", null, "=[1]Data!$C$3"), new("売上", null, "=[1]Data!$B$3:$B$9"),
                new("相対", null, "=[1]Data!B3")], externalBooks: links);

        var price = analyzer.Analyze("=単価*2", "集計");
        Assert.That(price.Externals, Is.EqualTo([new ExternalCellReference("売上.xlsx", "Data", "B3", 1, 3, 3, 2, 2,
            "120", CellValueType.Number, "単価")]));
        Assert.That(price.Operands!.Single(), Has.Property("Start").EqualTo(1).And.Property("Length").EqualTo(2)
            .And.Property("LinkOnly").False);
        Assert.That(price.UnresolvedReferences, Is.EqualTo(["外部ブックの値は、このブックに保存されたものです（外部のファイルは開いていません）"]));

        var range = analyzer.Analyze("=SUM(売上)", "集計");
        Assert.That(range.Externals!.Single().Address, Is.EqualTo("B3:B9"));
        Assert.That(range.Operands!.Single().LinkOnly, Is.True);

        var tested = analyzer.Analyze("=IF(状態=\"済\",単価,0)", "集計").Ifs!.Single();
        Assert.That(tested.Test!.Values![0].Literal, Is.EqualTo("\"\"済\""), "quotes in the kept text stay");
        Assert.That(tested.TrueValue!.Literal, Is.EqualTo("120"));
        Assert.That(analyzer.Analyze("=VLOOKUP(単価,A1:B9,2,FALSE)", "集計").Lookups!.Single().Arguments[0].Literal,
            Is.EqualTo("120"), "a lookup is estimated with the kept value");

        var relative = analyzer.Analyze("=相対", "集計");
        Assert.That(relative.Externals, Is.Null, "a relative name depends on the cell that uses it");
        Assert.That(relative.ExternalBooks, Is.EqualTo([1]));
    }

    [Test]
    public void SendsTheKeptValuesInsideTheRangesOnlyAlsoWithManyRanges()
    {
        // 30,000 rows each with a range of their own, and as many kept values that no range holds.
        const int rows = 30_000;
        var values = new Dictionary<string, ExternalCellValue>();
        for (var r = 1; r <= rows; r++)
        {
            values["Z" + r] = new("9", CellValueType.Number);
            values["B" + r] = new("1", CellValueType.Number);
        }
        var links = new Dictionary<int, ExternalWorkbookLink>
        {
            [1] = new("売上.xlsx", null, new Dictionary<string, IReadOnlyDictionary<string, ExternalCellValue>> { ["D"] = values })
        };
        var cells = Enumerable.Range(1, rows).Where(r => r != 5).Select(r => new CellSnapshot("A" + r, "=X", "1",
            CellValueType.Number, CellValueState.Cached, "", 0, Analysis: new([], [], Externals:
                [new("売上.xlsx", "D", $"A{r}:C{r}", 1, r, r, 1, 3)]))).ToArray();
        var clock = System.Diagnostics.Stopwatch.StartNew();
        var sheet = ExcelExternalLinks.Snapshots(links, [new SheetSnapshot("S", cells, [])])!.Single().Sheets.Single();
        TestContext.Out.WriteLine($"MEASURED {clock.ElapsedMilliseconds} ms");
        Assert.That(clock.Elapsed, Is.LessThan(TimeSpan.FromSeconds(3)));
        Assert.That(sheet.CellsOmitted, Is.False);
        Assert.That(sheet.Cells, Has.Length.EqualTo(rows - 1));
        Assert.That(sheet.Cells.Select(c => c.Address), Has.None.EqualTo("B5").And.None.StartsWith("Z"));
    }

    [Test]
    public async Task TellsWhichWorkbooksAFormulaUsesAlsoWhereItsCellsAreNotFound()
    {
        var links = new Dictionary<int, ExternalWorkbookLink>
        {
            [1] = new("売上.xlsx", @"C:\共有", new Dictionary<string, IReadOnlyDictionary<string, ExternalCellValue>>())
        };
        var analyzer = new FormulaReferenceAnalyzer(["集計"],
            [new("単価", null, "=[1]Data!$B$3"), new("税率", null, "0.1"), new("税込", null, "=[1]Data!$B$3*1.1"),
                new("税込単価", null, "=単価*1.1"), new("甲", null, "=乙+[2]X!$A$1"), new("乙", null, "=甲+単価")], externalBooks: links);
        int[]? Books(string formula) => analyzer.Analyze(formula, "集計").ExternalBooks;
        Assert.That(Books("=[1]Data!B3+[2]X!A1+[1]Data!B4"), Is.EqualTo([1, 2]));
        Assert.That(Books("=[1]!Rate*2"), Is.EqualTo([1]));
        Assert.That(Books("=SUM([2]!Sales[金額])"), Is.EqualTo([2]));
        Assert.That(Books("=単価*2"), Is.EqualTo([1]), "through a name of this workbook");
        Assert.That(Books("=税込単価"), Is.EqualTo([1]), "through a name used by another name");
        Assert.That(Books("=甲"), Is.EqualTo([1, 2]), "names that refer to each other");
        Assert.That(Books("=A1*税率"), Is.Null);
        Assert.That(analyzer.Analyze("=[1]!Rate", "集計").UnresolvedReferences, Is.EqualTo(["外部ブック「売上.xlsx」の名前は未対応"]));
        Assert.That(analyzer.Analyze("=税込", "集計").UnresolvedReferences, Does.Contain("外部ブック「売上.xlsx」を参照する名前は未対応"));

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
