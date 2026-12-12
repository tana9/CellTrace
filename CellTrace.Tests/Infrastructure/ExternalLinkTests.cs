using System.IO;
using CellTrace.Infrastructure.Excel;
using ClosedXML.Excel;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;
using NUnit.Framework;

namespace CellTrace.Tests.Infrastructure;

public sealed class ExternalLinkTests
{
    [Test]
    public void NamesAnotherWorkbooksCellsWithTheValuesKeptForThem()
    {
        var filename = Path.Combine(Path.GetTempPath(), $"CellTrace-{Guid.NewGuid():N}.xlsx");
        try
        {
            using (var workbook = new XLWorkbook())
            {
                var sheet = workbook.AddWorksheet("集計");
                sheet.Cell("A1").FormulaA1 = "[1]Data!B3*2";
                sheet.Cell("A2").FormulaA1 = "SUM([1]Data!B3:B9,[2]X!A1)";
                workbook.SaveAs(filename);
            }
            AddExternalLink(filename);

            var cells = new ClosedXmlWorkbookReader().Read(filename).Sheets[0].Cells.ToDictionary(c => c.Address);
            var single = cells["A1"].Analysis!.Externals!.Single();
            Assert.That((single.Book, single.Sheet, single.Address, single.Value), Is.EqualTo(("売上 2026.xlsx", "Data", "B3", "42")));
            Assert.That(cells["A1"].Analysis!.UnresolvedReferences, Is.EqualTo(new[] { "外部ブックの参照は、その先をたどれません" }));
            var several = cells["A2"].Analysis!.Externals!;
            Assert.That(several.Select(x => (x.Book, x.Address, x.Value)),
                Is.EqualTo(new[] { ("売上 2026.xlsx", "B3:B9", (string?)null), ("[2]", "A1", null) }));
        }
        finally
        {
            if (File.Exists(filename)) File.Delete(filename);
        }
    }

    /// <summary>Links [1] to 売上 2026.xlsx, keeping 42 for its Data!B3, as Excel does when a formula refers to it.</summary>
    private static void AddExternalLink(string filename)
    {
        using var document = SpreadsheetDocument.Open(filename, true);
        var workbookPart = document.WorkbookPart!;
        var external = workbookPart.AddNewPart<ExternalWorkbookPart>("rIdExternal1");
        external.AddExternalRelationship(
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath",
            new Uri("file:///C:/%E5%85%B1%E6%9C%89/%E5%A3%B2%E4%B8%8A%202026.xlsx"), "rIdPath");
        external.ExternalLink = new ExternalLink(new ExternalBook(
            new SheetNames(new SheetName { Val = "Data" }),
            new SheetDataSet(new ExternalSheetData(
                new ExternalRow(new ExternalCell(new Xstring("42")) { CellReference = "B3" }) { RowIndex = 3 })
            { SheetId = 0 }))
        { Id = "rIdPath" });
        var workbook = workbookPart.Workbook!;
        workbook.InsertAfter(new ExternalReferences(new ExternalReference { Id = "rIdExternal1" }), workbook.Sheets);
    }
}
