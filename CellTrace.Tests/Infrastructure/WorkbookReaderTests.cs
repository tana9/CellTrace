using System.IO;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text.Json;
using System.Xml.Linq;
using CellTrace.Application.Workbooks;
using CellTrace.Domain.Workbooks;
using CellTrace.Infrastructure.Excel;
using ClosedXML.Excel;
using NUnit.Framework;

namespace CellTrace.Tests.Infrastructure;

public sealed class WorkbookReaderTests
{
    private static readonly JsonSerializerOptions WebJson = new(JsonSerializerDefaults.Web);

    [Test]
    public void PreservesCachedValuesAndLeavesWorkbookUnchanged()
    {
        var filename = Path.Combine(Path.GetTempPath(), $"CellTrace-{Guid.NewGuid():N}.xlsx");
        try
        {
            using (var w = new XLWorkbook())
            {
                var ws = w.AddWorksheet("入力");
                var output = w.AddWorksheet("結果");
                var tables = w.AddWorksheet("テーブル");
                tables.Cell("C3").Value = "数量";
                tables.Cell("D3").Value = "金額";
                tables.Cell("C4").Value = 2;
                tables.Cell("C5").Value = 3;
                tables.Cell("D4").Value = 300;
                tables.Cell("D5").Value = 500;
                tables.Range("C3:D5").CreateTable("FixtureDetails").ShowTotalsRow = true;
                ws.Cell("A1").Value = "見出し";
                ws.Range("A1:B1").Merge();
                ws.Cell("D8").Value = 120;
                ws.Cell("E8").Value = 250000;
                ws.Range("D8").AddToNamed("Target");
                ws.Range("E8").AddToNamed("Target", XLScope.Worksheet);
                output.Cell("C5").FormulaA1 = "入力!D8*入力!E8";
                output.Cell("C5").Style.NumberFormat.Format = "0.0%";
                output.Cell("C6").FormulaA1 = "入力!D8-120";
                output.Cell("C7").FormulaA1 = "入力!D8+1";
                w.SaveAs(filename);
            }
            // Inject explicit persisted caches so the test does not rely on ClosedXML evaluating the workbook.
            using (var zip = ZipFile.Open(filename, ZipArchiveMode.Update))
            {
                const string sheetPath = "xl/worksheets/sheet2.xml";
                var entry = zip.GetEntry(sheetPath)!;
                XDocument xml;
                using (var stream = entry.Open()) xml = XDocument.Load(stream);
                XNamespace ns = xml.Root!.Name.Namespace;
                foreach (var pair in new[] { ("C5", "30000000"), ("C6", "0"), ("C7", null) })
                {
                    var cell = xml.Descendants(ns + "c").Single(e => (string?)e.Attribute("r") == pair.Item1);
                    cell.SetElementValue(ns + "v", pair.Item2);
                }
                entry.Delete();
                using var target = zip.CreateEntry(sheetPath).Open();
                xml.Save(target);
            }
            var before = SHA256.HashData(File.ReadAllBytes(filename));
            var result = new ClosedXmlWorkbookReader().Read(filename);
            var data = result.Sheets.Single(s => s.Name == "結果");
            var outCell = data.Cells.Single(c => c.Address == "C5");
            Check(outCell.Formula == "=入力!D8*入力!E8" && outCell.Value == "30000000" && outCell.ValueState == CellValueState.Cached, "formula and cache");
            Check(data.Cells.Single(c => c.Address == "C6") is { Value: "0", ValueState: CellValueState.Cached }, "cached zero");
            Check(data.Cells.Single(c => c.Address == "C7") is { Value: null, ValueState: CellValueState.MissingCache }, "missing cache");
            Assert.That(outCell.FormattedValue, Is.EqualTo("3000000000.0%"));
            Assert.That(data.Cells.Single(c => c.Address == "C7").FormattedValue, Is.Null);
            var input = result.Sheets.Single(s => s.Name == "入力");
            Check(input.Cells.Single(c => c.Address == "D8") is { Value: "120", ValueState: CellValueState.Input }, "input");
            Check(input.MergedRanges.Single().Contains("A1:B1"), "merge");
            Check(result.Names.Any(n => n.Name == "Target" && n.SheetScope == null), "workbook scope");
            Check(result.Names.Any(n => n.Name == "Target" && n.SheetScope == "入力"), "sheet scope");
            var table = Enumerable.Single(result.Sheets.Single(s => s.Name == "テーブル").Tables!);
            Assert.That(table.Name, Is.EqualTo("FixtureDetails"));
            Assert.That(table.Columns.Select(c => c.Address), Is.EqualTo(["C4:C5", "D4:D5"]));
            Assert.That(table.Columns.Select(c => c.Name), Is.EqualTo(["数量", "金額"]));
            Check(before.SequenceEqual(SHA256.HashData(File.ReadAllBytes(filename))), "source unchanged");
            Console.WriteLine("PASS: formulas, saved cache, zero, missing cache, input, merged range, names, source unchanged.");
        }
        finally
        {
            if (File.Exists(filename)) File.Delete(filename);
        }
    }

    [Test]
    public void BundledSampleHasExpectedTotalsAndNamedRange()
    {
        var workbook = new ClosedXmlWorkbookReader().Read(Path.Combine(AppContext.BaseDirectory, "samples", "SalesSample.xlsx"));
        Assert.That(workbook.Sheets.Length, Is.EqualTo(4));
        Assert.That(workbook.Sheets.Where(sheet => sheet.IsHidden).Select(sheet => sheet.Name), Is.EqualTo(["作業用"]));
        // ClosedXML saves each width with Excel's 0.71 character padding added.
        var widths = (string sheet) => workbook.Sheets.Single(s => s.Name == sheet).ColumnWidths;
        Assert.That(widths("集計"), Is.EqualTo([new ColumnWidthSnapshot(1, 1, 30.710625), new ColumnWidthSnapshot(2, 2, 14.710625)]));
        Assert.That(widths("売上明細"), Is.EqualTo([
            new ColumnWidthSnapshot(1, 1, 12.710625), new ColumnWidthSnapshot(2, 2, 10.710625),
            new ColumnWidthSnapshot(3, 3, 7.710625), new ColumnWidthSnapshot(4, 5, 12.710625),
            new ColumnWidthSnapshot(6, 6, 9.140625, IsHidden: true), new ColumnWidthSnapshot(7, 9, 9.710625)]));
        var work = workbook.Sheets.Single(s => s.Name == "作業用");
        Assert.That((work.ColumnWidths, work.DefaultColumnWidth, work.DefaultColumnWidthIsOpenXml),
            Is.EqualTo((Array.Empty<ColumnWidthSnapshot>(), 16.710625, true)));
        var settingsRows = workbook.Sheets.Single(s => s.Name == "設定").RowHeights;
        Assert.That(settingsRows, Is.EqualTo([new RowHeightSnapshot(1, 1, 24), new RowHeightSnapshot(9, 9, 15, IsHidden: true)]));
        var looks = (string sheet, string address) =>
        {
            var target = workbook.Sheets.Single(s => s.Name == sheet);
            return target.CellStyles![target.Cells.Single(c => c.Address == address).Style!.Value];
        };
        Assert.That(looks("売上明細", "A3"), Is.EqualTo(new CellStyleSnapshot("#1F4E78", "#FFFFFF", true)));
        var line = (int width, string kind) => new CellBorderSnapshot(width, kind, "#000000");
        Assert.That(looks("集計", "B5"), Is.EqualTo(new CellStyleSnapshot("#FFF2CC", Bold: true, Top: line(1, "dotted"),
            Right: line(1, "solid"), Bottom: line(3, "double"), Left: line(1, "dotted"))), "the total, boxed with a double line below");
        Assert.That(looks("集計", "A1").FontScale, Is.EqualTo(1.27), "a 14pt title in an 11pt workbook");
        Assert.That(looks("作業用", "A3").Italic, Is.True);
        var band = workbook.Sheets.Single(s => s.Name == "作業用");
        Assert.That(band.RowStyles!.Select(run => (run.First, run.Last, band.CellStyles![run.Style])),
            Is.EqualTo(new[] { (2, 2, new CellStyleSnapshot("#F2F2F2")) }), "a whole row filled as a band");
        Assert.That(looks("売上明細", "C4"), Is.EqualTo(new CellStyleSnapshot("#C6EFCE", Bold: true)), "a quantity over 10, by a conditional format");
        Assert.That(looks("売上明細", "E4").Fill, Is.EqualTo("#63BE7B"), "the largest subtotal at the green end of its colour scale");
        Assert.That(looks("集計", "B15"), Is.EqualTo(new CellStyleSnapshot(FontColor: "#C00000")));
        Assert.That(looks("集計", "B22"), Is.EqualTo(new CellStyleSnapshot(FontColor: "#FF0000")), "-760 in red by its number format");
        Assert.That(workbook.Sheets[0].Cells.Single(c => c.Address == "B21").Style, Is.Null, "a positive number stays plain");
        Assert.That(looks("設定", "B3").Fill, Is.Not.Null.And.Not.EqualTo("#FFFFFF"), "a theme colour with its tint");
        var emptyInput = workbook.Sheets.Single(s => s.Name == "設定").Cells.Single(c => c.Address == "B11");
        Assert.That((emptyInput.ValueState, emptyInput.Value), Is.EqualTo((CellValueState.Blank, (string?)null)));
        var box = line(1, "solid");
        Assert.That(looks("設定", "B11"), Is.EqualTo(new CellStyleSnapshot(looks("設定", "B3").Fill, Top: box, Right: box, Bottom: box, Left: box)),
            "an empty cell keeps only its fill and borders");
        Assert.That(workbook.Names.Any(n => n.Name == "SalesAmounts" && n.SheetScope is null), Is.True);
        var summary = workbook.Sheets[0];
        Assert.That(Enumerable.Single(summary.Cells.Single(c => c.Address == "B16").Analysis!.UnresolvedReferences!), Does.Contain("INDIRECT"));
        Assert.That(summary.Cells.Single(c => c.Address == "B17").Analysis!.UnresolvedReferences, Is.Null);
        var sampleError = summary.Cells.Single(c => c.Address == "B15");
        Assert.That((sampleError.ValueType, sampleError.ValueState, sampleError.Value), Is.EqualTo((CellValueType.Error, CellValueState.Cached, "#DIV/0!")));
        var sampleMissing = workbook.Sheets.Single(s => s.Name == "設定").Cells.Single(c => c.Address == "B6");
        Assert.That(sampleMissing.Formula, Is.EqualTo("=B3+1"));
        Assert.That(sampleMissing.ValueState, Is.EqualTo(CellValueState.MissingCache));
        Assert.That(sampleMissing.Value, Is.Null);
        var nestedIf = summary.Cells.Single(c => c.Address == "B24");
        Assert.That((nestedIf.ValueState, nestedIf.Value), Is.EqualTo((CellValueState.Cached, "3600")));
        Assert.That(nestedIf.Analysis!.Ifs, Has.Length.EqualTo(2));
        Assert.That(nestedIf.Analysis.Ifs![0].Condition.Refs.Select(r => r.Addr), Is.EqualTo(["B5"]));
        Assert.That(nestedIf.Analysis.Ifs[1].Condition.Refs.Select(r => r.Addr), Is.EqualTo(["B8"]));
        var missingIf = summary.Cells.Single(c => c.Address == "B25");
        Assert.That(missingIf.ValueState, Is.EqualTo(CellValueState.MissingCache));
        Assert.That(missingIf.Analysis!.Ifs![0].Condition.Refs.Single().Addr, Is.EqualTo("B6"));
        var structured = summary.Cells.Single(c => c.Address == "B10").Analysis!;
        Assert.That(structured.HasStaticSumRanges, Is.True);
        Assert.That(Enumerable.Single(structured.Refs).Addr, Is.EqualTo("E4:E7"));
        foreach (var (cell, expected) in new[] { ("B11", "E8"), ("B12", "E3"), ("B13", "E3:E8") })
            Assert.That(Enumerable.Single(summary.Cells.Single(c => c.Address == cell).Analysis!.Refs).Addr, Is.EqualTo(expected));
        var totalCell = workbook.Sheets[1].Cells.Single(c => c.Address == "E8");
        Assert.That(Enumerable.Single(totalCell.Analysis!.Refs).Addr, Is.EqualTo("E4:E7"));
        Assert.That(summary.Cells.Single(c => c.Address == "B3").Value, Is.EqualTo("11240"));
        var rowFormula = workbook.Sheets[1].Cells.Single(c => c.Address == "E7");
        Assert.That(rowFormula.Value, Is.EqualTo("600"));
        Assert.That(rowFormula.Analysis!.Refs.Select(r => r.Addr!).ToArray(), Is.EqualTo(["C7", "D7"]));
        Assert.That(summary.Cells.Single(c => c.Address == "B5").Value, Is.EqualTo("12364"));
        Assert.That(summary.Cells.Single(c => c.Address == "B9").Value, Is.EqualTo("9600"));
        var table = Enumerable.Single(workbook.Sheets[1].Tables!);
        Assert.That(table.Name, Is.EqualTo("SalesDetails"));
        Assert.That(table.Columns[4], Is.EqualTo(new TableColumnSnapshot("小計（円）", "E4:E7")));
        var sum = summary.Cells.Single(c => c.Address == "B9").Analysis!;
        Assert.That(sum.HasStaticSumRanges, Is.True);
        Assert.That(sum.Refs.Select(r => r.Addr), Is.EqualTo(["E4:E5", "E7"]));
        File.WriteAllText(Path.Combine(AppContext.BaseDirectory, "sales-snapshot.json"),
            JsonSerializer.Serialize(workbook, WebJson));
    }

    /// <summary>
    /// Writes a workbook near the cell limit (large.xlsx beside the tests) and times reading it twice; writes its
    /// snapshot for measure-large.cjs, which times the viewer. A measurement, run on purpose:
    /// $env:CELLTRACE_MEASURE='1'; dotnet test -c Release --filter FullyQualifiedName~MeasuresAWorkbookNearTheCellLimit
    /// </summary>
    [Test]
    public void MeasuresAWorkbookNearTheCellLimit()
    {
        if (Environment.GetEnvironmentVariable("CELLTRACE_MEASURE") != "1")
            Assert.Ignore("Set CELLTRACE_MEASURE=1 to measure.");
        var filename = Path.Combine(AppContext.BaseDirectory, "large.xlsx");
        using (var book = new XLWorkbook())
        {
            // Four sheets of 2,000 rows × 12 columns: 9 columns of numbers, 3 of formulas, 96,000 cells in all.
            for (var s = 1; s <= 4; s++)
            {
                var sheet = book.AddWorksheet($"明細{s}");
                for (var row = 1; row <= 2000; row++)
                {
                    for (var column = 1; column <= 9; column++)
                        sheet.Cell(row, column).Value = row * column;
                    sheet.Cell(row, 10).FormulaA1 = $"A{row}*B{row}+$C$1";
                    sheet.Cell(row, 11).FormulaA1 = $"SUM(A{row}:I{row})";
                    sheet.Cell(row, 12).FormulaA1 = row == 1 ? "J1" : $"L{row - 1}+J{row}";
                }
                sheet.Range("A1:I2000").Style.NumberFormat.Format = "#,##0";
                sheet.Range("J1:L2000").Style.Fill.BackgroundColor = XLColor.FromHtml("#FFF2CC");
            }
            book.SaveAs(filename);
        }

        var watch = System.Diagnostics.Stopwatch.StartNew();
        var workbook = new ClosedXmlWorkbookReader().Read(filename);
        var first = watch.ElapsedMilliseconds;
        watch.Restart();
        _ = new ClosedXmlWorkbookReader().Read(filename);
        TestContext.Out.WriteLine($"read {workbook.Sheets.Sum(s => s.Cells.Length)} cells: {first} ms, again {watch.ElapsedMilliseconds} ms");
        File.WriteAllText(Path.Combine(AppContext.BaseDirectory, "large-snapshot.json"), JsonSerializer.Serialize(workbook, WebJson));
    }
    [Test]
    public void SaysWhenASheetHasMoreFormattedEmptyCellsThanItSends()
    {
        var filename = Path.Combine(Path.GetTempPath(), $"CellTrace-{Guid.NewGuid():N}.xlsx");
        try
        {
            using (var book = new XLWorkbook())
            {
                var many = book.AddWorksheet("多い");
                many.Cell("D1").Value = "値";
                // 10,002 empty cells with a fill of their own, not a whole row or column.
                many.Range("A1:B5001").Style.Fill.BackgroundColor = XLColor.FromHtml("#FFF2CC");
                var few = book.AddWorksheet("少ない");
                few.Cell("A1").Style.Fill.BackgroundColor = XLColor.FromHtml("#FFF2CC");
                book.SaveAs(filename);
            }

            var workbook = new ClosedXmlWorkbookReader().Read(filename);

            var cut = workbook.Sheets.Single(s => s.Name == "多い");
            Assert.That(cut.BlankCellsOmitted, Is.True);
            Assert.That(cut.Cells.Count(c => c.ValueState == CellValueState.Blank),
                Is.EqualTo(WorkbookLimits.MaximumFilledBlankCellsPerSheet));
            Assert.That(cut.Cells.Single(c => c.Address == "D1").Value, Is.EqualTo("値"));
            Assert.That(workbook.Sheets.Single(s => s.Name == "少ない").BlankCellsOmitted, Is.False);
        }
        finally
        {
            if (File.Exists(filename)) File.Delete(filename);
        }
    }

    [Test]
    public void ReadsWorkbookKeptOpenForWritingByAnotherProgram()
    {
        var filename = Path.Combine(Path.GetTempPath(), $"CellTrace-{Guid.NewGuid():N}.xlsx");
        try
        {
            File.Copy(Path.Combine(AppContext.BaseDirectory, "samples", "SalesSample.xlsx"), filename);
            // Excel holds an open workbook with write access and lets others only read it.
            using var excel = new FileStream(filename, FileMode.Open, FileAccess.ReadWrite, FileShare.Read);

            var workbook = new ClosedXmlWorkbookReader().Read(filename);

            Assert.That(workbook.Sheets.Length, Is.EqualTo(4));
        }
        finally
        {
            if (File.Exists(filename)) File.Delete(filename);
        }
    }

    [Test]
    public void ReadsWorksheetDefaultAndCustomColumnWidths()
    {
        var filename = Path.Combine(Path.GetTempPath(), $"CellTrace-{Guid.NewGuid():N}.xlsx");
        try
        {
            using (var workbook = new XLWorkbook())
            {
                var sheet = workbook.AddWorksheet("列幅");
                sheet.ColumnWidth = 14.25;
                sheet.Column(4).Width = 20;
                sheet.Column(5).Width = 20;
                sheet.Column(7).Hide();
                sheet.Column(9).Width = 18;
                sheet.Column(16_384).Width = 30;
                workbook.SaveAs(filename);
            }

            var workbookSnapshot = new ClosedXmlWorkbookReader().Read(filename);
            var sheetSnapshot = workbookSnapshot.Sheets.Single();

            Assert.That(workbookSnapshot.DefaultFontName, Is.EqualTo("Calibri"));
            Assert.That(workbookSnapshot.DefaultFontSize, Is.EqualTo(11));
            Assert.That(sheetSnapshot.DefaultColumnWidth, Is.EqualTo(14.960625).Within(0.000001));
            Assert.That(sheetSnapshot.DefaultColumnWidthIsOpenXml, Is.True);
            Assert.That(sheetSnapshot.ColumnWidths, Is.EqualTo([
                new ColumnWidthSnapshot(4, 5, 20.710625),
                new ColumnWidthSnapshot(7, 7, 14.960625, IsHidden: true),
                new ColumnWidthSnapshot(9, 9, 18.710625),
                new ColumnWidthSnapshot(16_384, 16_384, 30.710625)
            ]));
        }
        finally
        {
            if (File.Exists(filename)) File.Delete(filename);
        }
    }

    [TestCase(XLCalculateMode.Manual, true)]
    [TestCase(XLCalculateMode.Auto, false)]
    public void ReadsWhetherTheWorkbookWasSavedInManualCalculation(XLCalculateMode mode, bool manual)
    {
        var filename = Path.Combine(Path.GetTempPath(), $"CellTrace-{Guid.NewGuid():N}.xlsx");
        try
        {
            using (var workbook = new XLWorkbook())
            {
                workbook.AddWorksheet("Calc").Cell("A1").Value = 1;
                workbook.CalculateMode = mode;
                workbook.SaveAs(filename);
            }

            Assert.That(new ClosedXmlWorkbookReader().Read(filename).ManualCalculation, Is.EqualTo(manual));
        }
        finally
        {
            if (File.Exists(filename)) File.Delete(filename);
        }
    }

    [Test]
    public void ReadsWorkbookDefaultFont()
    {
        var filename = Path.Combine(Path.GetTempPath(), $"CellTrace-{Guid.NewGuid():N}.xlsx");
        try
        {
            using (var workbook = new XLWorkbook())
            {
                workbook.AddWorksheet("Font");
                workbook.SaveAs(filename);
            }
            using (var document = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(filename, true))
            {
                var styles = document.WorkbookPart!.WorkbookStylesPart!.Stylesheet!;
                var fonts = styles.Fonts!;
                var fontId = (uint)fonts.ChildElements.Count;
                fonts.AppendChild(new DocumentFormat.OpenXml.Spreadsheet.Font(
                    new DocumentFormat.OpenXml.Spreadsheet.FontSize { Val = 10 },
                    new DocumentFormat.OpenXml.Spreadsheet.FontName { Val = "Arial" }));
                styles.CellStyleFormats!.Elements<DocumentFormat.OpenXml.Spreadsheet.CellFormat>()
                    .First().FontId = fontId;
                fonts.Count = (uint)fonts.ChildElements.Count;
                styles.Save();
            }

            var snapshot = new ClosedXmlWorkbookReader().Read(filename);

            Assert.That(snapshot.DefaultFontName, Is.EqualTo("Arial"));
            Assert.That(snapshot.DefaultFontSize, Is.EqualTo(10));
        }
        finally
        {
            if (File.Exists(filename)) File.Delete(filename);
        }
    }

    [Test]
    public void ReadsMacroEnabledWorkbookWithoutTouchingItsMacros()
    {
        var filename = Path.Combine(Path.GetTempPath(), $"CellTrace-{Guid.NewGuid():N}.xlsm");
        try
        {
            File.Copy(Path.Combine(AppContext.BaseDirectory, "samples", "SalesSample.xlsx"), filename);
            using (var document = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(filename, isEditable: true))
            {
                // A macro-enabled package: different main content type plus a VBA project part.
                document.ChangeDocumentType(DocumentFormat.OpenXml.SpreadsheetDocumentType.MacroEnabledWorkbook);
                using var vba = new MemoryStream([0xCC, 0x61, 0x00, 0x00]);
                document.WorkbookPart!.AddNewPart<DocumentFormat.OpenXml.Packaging.VbaProjectPart>().FeedData(vba);
            }
            var before = SHA256.HashData(File.ReadAllBytes(filename));

            var workbook = new ClosedXmlWorkbookReader().Read(filename);

            Assert.That(workbook.FileName, Is.EqualTo(Path.GetFileName(filename)));
            Assert.That(workbook.Sheets.Length, Is.EqualTo(4));
            Assert.That(workbook.Sheets[0].Cells.Any(c => c.Formula is not null), Is.True);
            Assert.That(SHA256.HashData(File.ReadAllBytes(filename)), Is.EqualTo(before));
        }
        finally
        {
            if (File.Exists(filename)) File.Delete(filename);
        }
    }

    [Test]
    public void NumbersFormulasCopiedDownOrAcrossAsOneShape()
    {
        using var content = new MemoryStream();
        using (var w = new XLWorkbook())
        {
            var ws = w.AddWorksheet("明細");
            ws.Cell("E4").FormulaA1 = "C4*D4";
            ws.Cell("E5").FormulaA1 = "C5 * d5";
            ws.Cell("E6").FormulaA1 = "C6*D7";
            ws.Cell("E7").FormulaA1 = "$C$4*D7";
            ws.Cell("E8").FormulaA1 = "$C$4*D8";
            ws.Cell("F4").FormulaA1 = "D4*E4";
            ws.Cell("G4").FormulaA1 = "IF(A4=\"c4 * d4\",1,0)";
            ws.Cell("G5").FormulaA1 = "IF(A5=\"C5*D5\",1,0)";
            ws.Cell("C4").Value = 2;
            w.AddWorksheet("別").Cell("E4").FormulaA1 = "D4*E4";
            w.SaveAs(content);
        }

        var bytes = content.ToArray();
        var book = new ClosedXmlWorkbookReader().Read(() => new MemoryStream(bytes), "shapes.xlsx");
        var shape = book.Sheets[0].Cells.ToDictionary(c => c.Address, c => c.FormulaShape);

        Assert.Multiple(() =>
        {
            Assert.That(shape["E4"], Is.Not.Null);
            Assert.That(shape["E5"], Is.EqualTo(shape["E4"]), "spacing and letter case do not count");
            Assert.That(shape["F4"], Is.EqualTo(shape["E4"]), "copied across");
            Assert.That(shape["E6"], Is.Not.EqualTo(shape["E4"]), "a reference one row off breaks the shape");
            Assert.That(shape["E8"], Is.EqualTo(shape["E7"]), "an absolute reference stays fixed");
            Assert.That(shape["E7"], Is.Not.EqualTo(shape["E4"]));
            Assert.That(shape["G5"], Is.Not.EqualTo(shape["G4"]), "text in quotes keeps its case");
            Assert.That(shape["C4"], Is.Null, "a typed value has no shape");
            Assert.That(book.Sheets[1].Cells.Single().FormulaShape, Is.EqualTo(1), "each sheet numbers its own");
        });
    }

    [Test]
    public void RejectsWorkbookOverCellLimitWhileReading()
    {
        using var content = new MemoryStream();
        using (var w = new XLWorkbook())
        {
            w.AddWorksheet("大量").Range(1, 1, WorkbookLimits.MaximumCellCount + 1, 1).Value = 1;
            w.SaveAs(content);
        }

        var bytes = content.ToArray();
        Assert.Throws<WorkbookNotSupportedException>(() =>
            new ClosedXmlWorkbookReader().Read(() => new MemoryStream(bytes), "large.xlsx"));
    }

    [Test]
    public void RejectsOversizedFileBeforeOrWhileCopyingIt()
    {
        var reader = new ClosedXmlWorkbookReader();
        // A seekable stream is refused from its length without being read.
        Assert.Throws<WorkbookNotSupportedException>(() =>
            reader.Read(() => new ZeroStream(WorkbookLimits.MaximumFileBytes + 1, seekable: true), "large.xlsx"));
        Assert.Throws<WorkbookNotSupportedException>(() =>
            reader.Read(() => new ZeroStream(WorkbookLimits.MaximumFileBytes + 1, seekable: false), "large.xlsx"));
    }

    [Test]
    public void ExplainsPasswordProtectedAndBrokenFilesInJapanese()
    {
        var reader = new ClosedXmlWorkbookReader();
        // Encrypted .xlsx files and legacy .xls files start with the OLE compound file signature.
        byte[] compound = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1, 0, 0, 0, 0];
        var encrypted = Assert.Throws<WorkbookNotSupportedException>(() =>
            reader.Read(() => new MemoryStream(compound), "protected.xlsx"));
        Assert.That(encrypted!.Message, Does.Contain("パスワード"));

        var broken = Assert.Throws<WorkbookNotSupportedException>(() =>
            reader.Read(() => new MemoryStream("not a workbook"u8.ToArray()), "broken.xlsx"));
        Assert.That(broken!.Message, Does.Contain("壊れている"));
    }

    [Test]
    public void StopsReadingWhenCancelled()
    {
        using var cancel = new CancellationTokenSource();
        cancel.Cancel();
        Assert.Catch<OperationCanceledException>(() => new ClosedXmlWorkbookReader().Read(
            Path.Combine(AppContext.BaseDirectory, "samples", "SalesSample.xlsx"), cancel.Token));
    }

    [Test]
    public void ReadsEachCellsFillFontColourAndBoldOncePerLook()
    {
        var filename = Path.Combine(Path.GetTempPath(), $"CellTrace-{Guid.NewGuid():N}.xlsx");
        try
        {
            using (var w = new XLWorkbook())
            {
                var ws = w.AddWorksheet("色");
                foreach (var address in new[] { "A1", "A2", "A3", "A4", "A5", "A6" })
                    ws.Cell(address).Value = address;
                ws.Range("A1:A2").Style.Fill.SetBackgroundColor(XLColor.FromArgb(255, 255, 0)).Font.SetBold();
                ws.Cell("A3").Style.Font.SetFontColor(XLColor.FromArgb(192, 0, 0));
                // Accent 1 lightened by 40 %, as Excel's palette offers it.
                ws.Cell("A4").Style.Fill.SetBackgroundColor(XLColor.FromTheme(XLThemeColor.Accent1, 0.4));
                ws.Cell("A5").Style.Fill.SetBackgroundColor(XLColor.White).Font.SetFontColor(XLColor.Black);
                w.SaveAs(filename);
            }

            var sheet = new ClosedXmlWorkbookReader().Read(filename).Sheets.Single();
            var style = (string address) => sheet.Cells.Single(c => c.Address == address).Style is { } id
                ? sheet.CellStyles![id]
                : null;

            Assert.That(style("A1"), Is.EqualTo(new CellStyleSnapshot("#FFFF00", Bold: true)));
            Assert.That(sheet.Cells.Single(c => c.Address == "A2").Style,
                Is.EqualTo(sheet.Cells.Single(c => c.Address == "A1").Style), "one look is listed once");
            Assert.That(style("A3"), Is.EqualTo(new CellStyleSnapshot(FontColor: "#C00000")));
            var accent = XLWorkbook.OpenFromTemplate(filename).Theme.ResolveThemeColor(XLThemeColor.Accent1).Color;
            var (r, g, b) = ExcelColors.Tinted(accent.R, accent.G, accent.B, 0.4);
            Assert.That(style("A4"), Is.EqualTo(new CellStyleSnapshot($"#{r:X2}{g:X2}{b:X2}")));
            Assert.That((r, g, b), Is.Not.EqualTo((accent.R, accent.G, accent.B)), "the tint lightens the theme colour");
            Assert.That(style("A5"), Is.Null, "a white fill and black text look plain");
            Assert.That(style("A6"), Is.Null);
            Assert.That(sheet.CellStyles, Has.Length.EqualTo(3));
        }
        finally
        {
            File.Delete(filename);
        }
    }

    /// <summary>
    /// Fixtures/ExcelStyles.xlsx was saved by Excel (Fixtures/make-excel-styles.ps1). Each expected colour is the
    /// one Excel itself reported for the cell, except the two Excel cannot give as one colour: the pattern and
    /// gradient fills, which the viewer shows as their mixed colour.
    /// </summary>
    [TestCase("A1", "#FFC000", null, false, TestName = "Excel solid fill")]
    [TestCase("A2", "#83CCEB", null, false, TestName = "Excel theme fill lightened")]
    [TestCase("A3", "#0B1D2F", null, false, TestName = "Excel theme fill darkened")]
    [TestCase("A4", "#FF8000", null, false, TestName = "Excel 50 percent pattern mixes its colours")]
    [TestCase("A5", "#80D8A8", null, false, TestName = "Excel gradient shows its average colour")]
    [TestCase("A6", null, "#FFFFFF", false, TestName = "Excel theme font colour")]
    [TestCase("A7", "#0B3040", null, false, TestName = "Excel text 1 font counts as plain")]
    [TestCase("A8", "#002060", null, false, TestName = "Excel automatic font counts as plain")]
    [TestCase("A9", null, "#FF0000", true, TestName = "Excel red bold font")]
    [TestCase("A10", null, "#E97132", false, TestName = "Excel accent font")]
    [TestCase("A11", "#FFFF00", null, false, TestName = "Excel indexed fill")]
    public void ReadsColoursAsExcelShowsThem(string address, string? fill, string? fontColor, bool bold)
    {
        var sheet = new ClosedXmlWorkbookReader().Read(Path.Combine(AppContext.BaseDirectory, "Fixtures", "ExcelStyles.xlsx")).Sheets.Single();
        var style = sheet.CellStyles![sheet.Cells.Single(c => c.Address == address).Style!.Value];

        // Excel rounds tints through whole-number lightness, so allow a step or two per channel.
        AssertColour(style.Fill, fill);
        AssertColour(style.FontColor, fontColor);
        Assert.That(style.Bold ?? false, Is.EqualTo(bold));
    }

    [TestCase("#,##0;[Red]-#,##0", -5, "#FF0000", TestName = "Number format colours a negative number")]
    [TestCase("#,##0;[Red]-#,##0", 5, null, TestName = "Number format leaves a positive number plain")]
    [TestCase("[Blue]#,##0;[赤]-#,##0;[Color10]0", 0, "#008000", TestName = "Number format colours zero by palette")]
    [TestCase("[Blue]#,##0;[赤]-#,##0", -1, "#FF0000", TestName = "Number format reads Japanese colour names")]
    [TestCase("[>=100][Green]0;[<0][Magenta]0;0", 150, "#00FF00", TestName = "Number format condition takes its numbers")]
    [TestCase("[>=100][Green]0;[<0][Magenta]0;0", -3, "#FF00FF", TestName = "Number format second condition")]
    [TestCase("[>=100][Green]0;[<0][Magenta]0;0", 50, null, TestName = "Number format falls to its last section")]
    [TestCase("\"[Red]\"0", -1, null, TestName = "Number format ignores a colour name in quotes")]
    [TestCase("", -1, "#FF0000", 38, TestName = "Built-in number format 38 colours negatives")]
    public void ColoursAValueByItsNumberFormat(string format, double value, string? expected, int builtIn = 0)
    {
        var filename = Path.Combine(Path.GetTempPath(), $"CellTrace-{Guid.NewGuid():N}.xlsx");
        try
        {
            using (var w = new XLWorkbook())
            {
                var cell = w.AddWorksheet("数").Cell("A1");
                cell.Value = value;
                if (builtIn > 0) cell.Style.NumberFormat.NumberFormatId = builtIn;
                else cell.Style.NumberFormat.Format = format;
                cell.Style.Font.FontColor = XLColor.FromArgb(0, 0, 192);
                w.SaveAs(filename);
            }

            var sheet = new ClosedXmlWorkbookReader().Read(filename).Sheets.Single();
            var style = sheet.CellStyles![sheet.Cells.Single().Style!.Value];
            Assert.That(style.FontColor, Is.EqualTo(expected ?? "#0000C0"), "the format's colour takes the font colour's place");
        }
        finally
        {
            File.Delete(filename);
        }
    }

    [Test]
    public void ReadsTheFillOfCellsWithoutValues()
    {
        var filename = Path.Combine(Path.GetTempPath(), $"CellTrace-{Guid.NewGuid():N}.xlsx");
        try
        {
            using (var w = new XLWorkbook())
            {
                var ws = w.AddWorksheet("空");
                ws.Cell("A1").Value = "値";
                ws.Range("B2:C2").Style.Fill.BackgroundColor = XLColor.FromArgb(255, 242, 204);
                ws.Cell("B3").Style.Font.Bold = true;
                ws.Cell("B4").Style.Fill.BackgroundColor = XLColor.White;
                w.SaveAs(filename);
            }

            var sheet = new ClosedXmlWorkbookReader().Read(filename).Sheets.Single();
            Assert.That(sheet.Cells.Select(c => c.Address).Order(), Is.EqualTo(new[] { "A1", "B2", "C2" }),
                "bold or white alone does not show without a value");
            Assert.That(sheet.CellStyles![sheet.Cells.Single(c => c.Address == "B2").Style!.Value], Is.EqualTo(new CellStyleSnapshot("#FFF2CC")));
            Assert.That(sheet.Cells.Count(WorkbookLimits.Counts), Is.EqualTo(1), "a fill alone does not count towards the cell limit");
        }
        finally
        {
            File.Delete(filename);
        }
    }

    /// <summary>
    /// Fixtures/ExcelTables.xlsx holds a table in each of Excel's 60 built-in table styles and one in a custom style,
    /// saved by Excel with the colours it drew for each table's header, data rows and totals
    /// (Fixtures/make-excel-tables.ps1).
    /// </summary>
    [Test]
    public void ColoursTablesAsExcelDrawsTheirStyles()
    {
        var folder = Path.Combine(AppContext.BaseDirectory, "Fixtures");
        var sheet = new ClosedXmlWorkbookReader().Read(Path.Combine(folder, "ExcelTables.xlsx")).Sheets.Single();
        using var expected = JsonDocument.Parse(File.ReadAllText(Path.Combine(folder, "ExcelTables.expected.json")));
        var misses = new List<string>();
        foreach (var entry in expected.RootElement.EnumerateObject())
        {
            var want = entry.Value;
            var cell = sheet.Cells.Single(c => c.Address == entry.Name);
            var style = cell.Style is { } id ? sheet.CellStyles![id] : new CellStyleSnapshot();
            var fill = want.GetProperty("fill").GetString() is var f && f != "#FFFFFF" ? f : null;
            var font = want.GetProperty("font").GetString() is var t && t != "#000000" ? t : null;
            if (!SameColour(style.Fill, fill) || !SameColour(style.FontColor, font)
                || (style.Bold ?? false) != want.GetProperty("bold").GetBoolean())
                misses.Add($"{want.GetProperty("style").GetString()} {entry.Name}: {style} should be fill {fill}, font {font}, bold {want.GetProperty("bold").GetBoolean()}");
        }
        Assert.That(misses, Is.Empty);
    }

    /// <summary>
    /// Fixtures/ExcelConditional.xlsx holds comparisons with constants and cells, overlapping rules, a rule that stops
    /// the rest, colour scales, top and bottom, averages, duplicates, texts, errors and a data bar, saved by Excel with
    /// the colours it drew (Fixtures/make-excel-conditional.ps1).
    /// </summary>
    [Test]
    public void ColoursConditionalFormatsAsExcelDrawsThem()
    {
        var folder = Path.Combine(AppContext.BaseDirectory, "Fixtures");
        var sheet = new ClosedXmlWorkbookReader().Read(Path.Combine(folder, "ExcelConditional.xlsx")).Sheets.Single();
        using var expected = JsonDocument.Parse(File.ReadAllText(Path.Combine(folder, "ExcelConditional.expected.json")));
        var misses = new List<string>();
        foreach (var entry in expected.RootElement.EnumerateObject())
        {
            var want = entry.Value;
            var cell = sheet.Cells.Single(c => c.Address == entry.Name);
            var style = cell.Style is { } id ? sheet.CellStyles![id] : new CellStyleSnapshot();
            var fill = want.GetProperty("fill").GetString() is var f && f != "#FFFFFF" ? f : null;
            var font = want.GetProperty("font").GetString() is var t && t != "#000000" ? t : null;
            if (!SameColour(style.Fill, fill) || !SameColour(style.FontColor, font)
                || (style.Bold ?? false) != want.GetProperty("bold").GetBoolean())
                misses.Add($"{entry.Name}: {style} should be fill {fill}, font {font}, bold {want.GetProperty("bold").GetBoolean()}");
        }
        Assert.That(misses, Is.Empty);
        Assert.That(sheet.Cells.Where(c => c.Address.StartsWith('H')).Select(c => c.Style), Is.All.Null,
            "a rule with a formula is not evaluated");
        // Column X has a data bar as Excel 2010 and later draw it, from no length at the lowest value to the full cell.
        var bars = Enumerable.Range(1, 10).Select(row => sheet.Cells.Single(c => c.Address == $"X{row}"))
            .Select(c => sheet.CellStyles![c.Style!.Value].Bar!).ToArray();
        Assert.That(bars.Select(b => b.Length), Is.EqualTo(Enumerable.Range(0, 10).Select(i => (int)Math.Round(i * 100 / 9.0))));
        Assert.That(bars.Select(b => b.Color).Distinct(), Is.EqualTo(["#638EC6"]), "Excel's first data bar colour");
    }

    [Test]
    public void ReadsDiagonalLinesAndFontsOtherThanTheUsualOne()
    {
        var filename = Path.Combine(Path.GetTempPath(), $"CellTrace-{Guid.NewGuid():N}.xlsx");
        try
        {
            using (var book = new XLWorkbook())
            {
                var sheet = book.AddWorksheet("S");
                foreach (var address in new[] { "A1", "A2", "A3", "A4" })
                    sheet.Cell(address).Value = address;
                sheet.Cell("A1").Style.Border.SetDiagonalUp().Border.SetDiagonalBorder(XLBorderStyleValues.Thin)
                    .Border.SetDiagonalBorderColor(XLColor.FromHtml("#FF0000"));
                sheet.Cell("A2").Style.Border.SetDiagonalDown().Border.SetDiagonalBorder(XLBorderStyleValues.Medium);
                sheet.Cell("A3").Style.Font.FontName = "MS Gothic";
                book.SaveAs(filename);
            }

            var read = new ClosedXmlWorkbookReader().Read(filename).Sheets.Single();
            CellStyleSnapshot Look(string address) =>
                read.Cells.Single(c => c.Address == address).Style is { } id ? read.CellStyles![id] : new CellStyleSnapshot();
            Assert.That(Look("A1").DiagonalUp, Is.EqualTo(new CellBorderSnapshot(1, "solid", "#FF0000")));
            Assert.That(Look("A1").DiagonalDown, Is.Null);
            Assert.That(Look("A2").DiagonalDown, Is.EqualTo(new CellBorderSnapshot(2, "solid", "#000000")));
            Assert.That(Look("A3").FontName, Is.EqualTo("MS Gothic"));
            Assert.That(Look("A4"), Is.EqualTo(new CellStyleSnapshot()), "the usual font is not named");
        }
        finally
        {
            if (File.Exists(filename)) File.Delete(filename);
        }
    }

    /// <summary>Dates are compared with the day the workbook is read, as Excel does when it opens one.</summary>
    [Test]
    public void ColoursDatesInAPeriodAroundToday()
    {
        var filename = Path.Combine(Path.GetTempPath(), $"CellTrace-{Guid.NewGuid():N}.xlsx");
        try
        {
            using (var book = new XLWorkbook())
            {
                var sheet = book.AddWorksheet("Dates");
                var today = DateTime.Today;
                foreach (var (row, date) in new[] { (1, today), (2, today.AddDays(-3)), (3, today.AddDays(-7)), (4, today.AddDays(1)) })
                    sheet.Cell(row, 1).Value = date;
                sheet.Cell(1, 2).Value = today;
                sheet.Cell(2, 2).Value = today.AddDays(-1);
                sheet.Range("A1:A4").AddConditionalFormat().WhenDateIs(XLTimePeriod.InTheLast7Days).Fill.SetBackgroundColor(XLColor.FromHtml("#FFC7CE"));
                sheet.Range("B1:B2").AddConditionalFormat().WhenDateIs(XLTimePeriod.Yesterday).Font.SetBold();
                book.SaveAs(filename);
            }

            var read = new ClosedXmlWorkbookReader().Read(filename).Sheets.Single();
            CellStyleSnapshot? Look(string address) =>
                read.Cells.Single(c => c.Address == address).Style is { } id ? read.CellStyles![id] : null;
            Assert.That(new[] { "A1", "A2", "A3", "A4" }.Select(a => Look(a)?.Fill),
                Is.EqualTo(new[] { "#FFC7CE", "#FFC7CE", null, null }), "the last 7 days are today and the six before");
            Assert.That(Look("B1")?.Bold, Is.Null);
            Assert.That(Look("B2")?.Bold, Is.True);
        }
        finally
        {
            if (File.Exists(filename)) File.Delete(filename);
        }
    }

    /// <summary>
    /// Fixtures/ExcelReferences.xlsx holds formulas of each kind CellTrace follows, saved by Excel with the
    /// precedents Excel's trace finds and the text Excel shows (Fixtures/make-excel-references.ps1). The cells each
    /// formula refers to must be the ones Excel traces, and the saved value must read as Excel shows it.
    /// </summary>
    [Test]
    public void TracesReferencesAndShowsValuesAsExcelDoes()
    {
        var folder = Path.Combine(AppContext.BaseDirectory, "Fixtures");
        var workbook = new ClosedXmlWorkbookReader().Read(Path.Combine(folder, "ExcelReferences.xlsx"));
        using var expected = JsonDocument.Parse(File.ReadAllText(Path.Combine(folder, "ExcelReferences.expected.json")));
        var misses = new List<string>();
        foreach (var entry in expected.RootElement.EnumerateObject())
        {
            var (sheetName, address) = (entry.Name.Split('!')[0], entry.Name.Split('!')[1]);
            var cell = workbook.Sheets.Single(s => s.Name == sheetName).Cells.Single(c => c.Address == address);
            var text = entry.Value.GetProperty("text").GetString();
            var shown = cell.FormattedValue ?? cell.Value;
            if (shown != text)
                misses.Add($"{entry.Name} shows {shown}, Excel {text}");
            var traced = entry.Value.GetProperty("precedents").EnumerateArray()
                .SelectMany(p => Cells(p.GetString()!)).ToHashSet();
            var found = (cell.Analysis?.Refs ?? []).Where(r => r.Literal is null)
                .SelectMany(r => Cells($"{r.Sheet}!{r.Addr}")).ToHashSet();
            if (!found.SetEquals(traced))
                misses.Add($"{entry.Name} {cell.Formula} refers to [{string.Join(", ", found.Order())}], Excel traces [{string.Join(", ", traced.Order())}]");
        }
        Assert.That(misses, Is.Empty);
        // The viewer adds INDIRECT's saved target to these references; viewer-smoke.cjs checks it against Excel.
        File.WriteAllText(Path.Combine(AppContext.BaseDirectory, "excel-references-snapshot.json"),
            JsonSerializer.Serialize(workbook, WebJson));
    }

    /// <summary>The cells of a reference such as 入力!A1:B3, each as sheet!address.</summary>
    private static IEnumerable<string> Cells(string reference)
    {
        var (sheet, area) = (reference[..reference.LastIndexOf('!')], reference[(reference.LastIndexOf('!') + 1)..]);
        var corners = area.Replace("$", "").Split(':');
        CellPoint.TryParse(corners[0], out var first);
        CellPoint.TryParse(corners[^1], out var last);
        for (var row = Math.Min(first.Row, last.Row); row <= Math.Max(first.Row, last.Row); row++)
            for (var column = Math.Min(first.Column, last.Column); column <= Math.Max(first.Column, last.Column); column++)
                yield return $"{sheet}!{new CellPoint(row, column).ToA1()}";
    }

    private static bool SameColour(string? actual, string? expected)
    {
        if (actual is null || expected is null)
            return actual == expected;
        var channels = (string hex) => Enumerable.Range(0, 3).Select(i => Convert.ToInt32(hex.Substring(1 + i * 2, 2), 16));
        // Excel's own rounding of tints differs from the exact one by up to 3 of 255 in a channel, which cannot be seen.
        return channels(actual).Zip(channels(expected)).All(pair => Math.Abs(pair.First - pair.Second) <= 3);
    }

    [Test]
    public void ExcelPlainCellHasNoStyle()
    {
        var sheet = new ClosedXmlWorkbookReader().Read(Path.Combine(AppContext.BaseDirectory, "Fixtures", "ExcelStyles.xlsx")).Sheets.Single();
        Assert.That(sheet.Cells.Single(c => c.Address == "A12").Style, Is.Null);
    }

    /// <summary>
    /// Row 25 and column F of Fixtures/ExcelStyles.xlsx are formatted as a whole: Excel saves the format on the row
    /// and the column, and only their crossing as a cell.
    /// </summary>
    [Test]
    public void ReadsTheFormatsOfWholeRowsAndColumns()
    {
        var sheet = new ClosedXmlWorkbookReader().Read(Path.Combine(AppContext.BaseDirectory, "Fixtures", "ExcelStyles.xlsx")).Sheets.Single();
        var row = sheet.RowStyles!.Single();
        var column = sheet.ColumnStyles!.Single();
        var columnLook = new CellStyleSnapshot("#FCE4D6", Left: new CellBorderSnapshot(1, "solid", "#000000"));
        Assert.Multiple(() =>
        {
            Assert.That((row.First, row.Last, sheet.CellStyles![row.Style]), Is.EqualTo((25, 25, new CellStyleSnapshot("#E2EFDA"))));
            Assert.That((column.First, column.Last, sheet.CellStyles![column.Style]), Is.EqualTo((6, 6, columnLook)));
            Assert.That(sheet.Cells.Any(c => c.Address == "A25"), Is.False, "the row's empty cells are not sent one by one");
            Assert.That(sheet.CellStyles![sheet.Cells.Single(c => c.Address == "F25").Style!.Value], Is.EqualTo(columnLook),
                "Excel saves the crossing as a cell in the format applied last");
        });
    }

    /// <summary>The font styles and borders Excel saved in Fixtures/ExcelStyles.xlsx (A13:A20, C13, C15:D16).</summary>
    [Test]
    public void ReadsFontStylesAndBordersAsExcelSavesThem()
    {
        var sheet = new ClosedXmlWorkbookReader().Read(Path.Combine(AppContext.BaseDirectory, "Fixtures", "ExcelStyles.xlsx")).Sheets.Single();
        CellStyleSnapshot Look(string address) =>
            sheet.Cells.Single(c => c.Address == address).Style is { } id ? sheet.CellStyles![id] : new CellStyleSnapshot();
        var black = (int width, string line) => new CellBorderSnapshot(width, line, "#000000");
        var red = new CellBorderSnapshot(1, "solid", "#FF0000");
        var thick = black(3, "solid");
        Assert.Multiple(() =>
        {
            Assert.That(Look("A13"), Is.EqualTo(new CellStyleSnapshot(Italic: true)));
            Assert.That(Look("A14"), Is.EqualTo(new CellStyleSnapshot(Underline: true)));
            Assert.That(Look("A15"), Is.EqualTo(new CellStyleSnapshot(Strikethrough: true)));
            Assert.That(Look("A16"), Is.EqualTo(new CellStyleSnapshot(FontScale: 1.5)));
            Assert.That(Look("A17"), Is.EqualTo(new CellStyleSnapshot(Top: red, Right: red, Bottom: red, Left: red)));
            Assert.That(Look("A18"), Is.EqualTo(new CellStyleSnapshot(Top: red, Bottom: black(2, "solid"))),
                "Excel moves the box's bottom edge above to the top of the cell below");
            Assert.That(Look("A19"), Is.EqualTo(new CellStyleSnapshot(Top: black(2, "solid"), Bottom: black(3, "double"))));
            Assert.That(Look("A20"), Is.EqualTo(new CellStyleSnapshot(Top: black(3, "double"), Right: black(1, "dotted"), Left: black(1, "dashed"))));
            Assert.That(sheet.Cells.Single(c => c.Address == "C13").ValueType, Is.EqualTo(CellValueType.Blank));
            var box = black(1, "solid");
            Assert.That(Look("C13"), Is.EqualTo(new CellStyleSnapshot(Top: box, Right: box, Bottom: box, Left: box)));
            Assert.That(Look("C15"), Is.EqualTo(new CellStyleSnapshot(Top: thick, Right: thick, Bottom: thick, Left: thick)),
                "a merged area takes its right and bottom edges from its last column and row");
        });
    }

    private static void AssertColour(string? actual, string? expected)
    {
        if (expected is null || actual is null)
        {
            Assert.That(actual, Is.EqualTo(expected));
            return;
        }
        var channels = (string hex) => Enumerable.Range(0, 3).Select(i => Convert.ToInt32(hex.Substring(1 + i * 2, 2), 16)).ToArray();
        var (a, e) = (channels(actual), channels(expected));
        Assert.That(a.Zip(e).All(pair => Math.Abs(pair.First - pair.Second) <= 2), Is.True, $"{actual} should be {expected}");
    }

    [Test]
    public void ReadsFrozenPanesButNotASplitThatScrolls()
    {
        var filename = Path.Combine(Path.GetTempPath(), $"CellTrace-{Guid.NewGuid():N}.xlsx");
        try
        {
            using (var w = new XLWorkbook())
            {
                var frozen = w.AddWorksheet("固定");
                frozen.Cell("A1").Value = 1;
                frozen.SheetView.Freeze(2, 1);
                var rows = w.AddWorksheet("行だけ");
                rows.Cell("A1").Value = 1;
                rows.SheetView.FreezeRows(3);
                var split = w.AddWorksheet("分割");
                split.Cell("A1").Value = 1;
                split.SheetView.SplitRow = 4;
                split.SheetView.SplitColumn = 2;
                w.AddWorksheet("なし").Cell("A1").Value = 1;
                w.SaveAs(filename);
            }
            // ClosedXML saves every split frozen; a split the user can drag in Excel has the state split.
            using (var document = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(filename, true))
            {
                var workbook = document.WorkbookPart!;
                var sheet = workbook.Workbook!.Descendants<DocumentFormat.OpenXml.Spreadsheet.Sheet>().Single(s => s.Name == "分割");
                var part = (DocumentFormat.OpenXml.Packaging.WorksheetPart)workbook.GetPartById(sheet.Id!);
                part.Worksheet!.Descendants<DocumentFormat.OpenXml.Spreadsheet.Pane>().Single().State =
                    DocumentFormat.OpenXml.Spreadsheet.PaneStateValues.Split;
            }

            var sheets = new ClosedXmlWorkbookReader().Read(filename).Sheets;
            Assert.That(sheets.Select(s => (s.Name, s.FrozenRows, s.FrozenColumns)).ToArray(), Is.EqualTo(new[]
            {
                ("固定", 2, 1), ("行だけ", 3, 0), ("分割", 0, 0), ("なし", 0, 0),
            }));
        }
        finally
        {
            File.Delete(filename);
        }
    }

    [Test]
    public void ReadsRowHeightsAndHiddenRowsAsRuns()
    {
        var filename = Path.Combine(Path.GetTempPath(), $"CellTrace-{Guid.NewGuid():N}.xlsx");
        try
        {
            using (var w = new XLWorkbook())
            {
                var ws = w.AddWorksheet("行");
                for (var row = 1; row <= 8; row++)
                    ws.Cell(row, 1).Value = row;
                ws.Row(2).Height = 30;
                ws.Row(3).Height = 30;
                ws.Rows(5, 6).Hide();
                ws.Row(8).Height = 9;
                w.SaveAs(filename);
            }

            var sheet = new ClosedXmlWorkbookReader().Read(filename).Sheets.Single();
            Assert.That(sheet.DefaultRowHeight, Is.EqualTo(15));
            Assert.That(sheet.RowHeights!.Select(r => (r.FirstRow, r.LastRow, r.IsHidden)),
                Is.EqualTo(new[] { (2, 3, false), (5, 6, true), (8, 8, false) }));
            Assert.That(sheet.RowHeights![0].Height, Is.EqualTo(30));
            Assert.That(sheet.RowHeights![2].Height, Is.EqualTo(9));
        }
        finally
        {
            File.Delete(filename);
        }
    }

    // Excel's palette for Accent 1 (#4472C4): lighter 40 % is #8EAADB, darker 50 % is #1F3864. Excel rounds
    // through whole-number lightness, so a channel may differ by one.
    [TestCase(68, 114, 196, 0, 68, 114, 196)]
    [TestCase(68, 114, 196, 0.4, 143, 170, 220)]
    [TestCase(68, 114, 196, -0.5, 32, 56, 100)]
    [TestCase(68, 114, 196, 1, 255, 255, 255)]
    [TestCase(68, 114, 196, -1, 0, 0, 0)]
    public void TintsLikeExcel(int red, int green, int blue, double tint, int r, int g, int b) =>
        Assert.That(ExcelColors.Tinted(red, green, blue, tint), Is.EqualTo((r, g, b)));

    [Test]
    public void OpensWorkbookWhosePrintAreaGrowsWithItsData()
    {
        byte[] saved;
        using (var content = new MemoryStream())
        {
            using (var w = new XLWorkbook())
            {
                var ws = w.AddWorksheet("明細");
                ws.Cell("A1").Value = "品名";
                ws.Cell("A2").Value = "りんご";
                ws.Cell("B2").FormulaA1 = "COUNTA(A:A)";
                ws.Range("A2").AddToNamed("先頭");
                w.SaveAs(content);
            }
            saved = content.ToArray();
        }
        // Excel saves a print area that follows the data as a formula; ClosedXML stopped at the "!" inside INDEX.
        var bytes = WithPrintNames(saved,
            ("_xlnm.Print_Area", "明細!$A$1:INDEX(明細!$B:$B,COUNTA(明細!$A:$A))"),
            ("_xlnm.Print_Titles", "明細!$1:$1"));
        var original = bytes.ToArray();

        var result = new ClosedXmlWorkbookReader().Read(() => new MemoryStream(bytes), "可変の印刷範囲.xlsx");

        var sheet = result.Sheets.Single();
        Assert.That(sheet.Name, Is.EqualTo("明細"));
        Assert.That(sheet.Cells.Single(c => c.Address == "A2").Value, Is.EqualTo("りんご"));
        Assert.That(sheet.Cells.Single(c => c.Address == "B2").Formula, Is.EqualTo("=COUNTA(A:A)"));
        Assert.That(result.Names.Select(n => n.Name), Is.EqualTo(new[] { "先頭" }));
        Assert.That(bytes, Is.EqualTo(original), "the workbook's own bytes stay as they were");
    }

    [Test]
    public void LeavesOutOnlyThePrintNamesClosedXmlCannotRead()
    {
        byte[] saved;
        using (var content = new MemoryStream())
        {
            using (var w = new XLWorkbook())
            {
                w.AddWorksheet("明細").Cell("A1").Value = 1;
                w.AddWorksheet("Sheet (2)").Cell("A1").Value = 2;
                w.Worksheet(1).Range("A1").AddToNamed("先頭");
                w.SaveAs(content);
            }
            saved = content.ToArray();
        }

        var plain = WithPrintNames(saved,
            ("_xlnm.Print_Area", "明細!$A$1:$D$20,'Sheet (2)'!$A:$C"), ("_xlnm.Print_Titles", "明細!$1:$2"));
        Assert.That(ExcelPrintNames.WithoutUnreadable(plain), Is.SameAs(plain), "plain print ranges need no copy");

        var growing = WithPrintNames(saved,
            ("_xlnm.Print_Area", "OFFSET(明細!$A$1,0,0,COUNTA(明細!$A:$A),4)"),
            ("_xlnm.Print_Titles", "'Sheet (2)'!$A:$A"));
        Assert.That(NamesIn(ExcelPrintNames.WithoutUnreadable(growing)),
            Is.EquivalentTo(new[] { "先頭", "_xlnm.Print_Titles" }));
    }

    /// <summary>Adds print names for the first sheet to a saved workbook, as Excel writes them.</summary>
    private static byte[] WithPrintNames(byte[] workbook, params (string Name, string Text)[] names)
    {
        using var package = new MemoryStream();
        package.Write(workbook);
        using (var zip = new ZipArchive(package, ZipArchiveMode.Update, leaveOpen: true))
        {
            const string workbookPath = "xl/workbook.xml";
            var entry = zip.GetEntry(workbookPath)!;
            XDocument xml;
            using (var stream = entry.Open()) xml = XDocument.Load(stream);
            XNamespace ns = xml.Root!.Name.Namespace;
            var definedNames = xml.Root.Element(ns + "definedNames")!;
            foreach (var (name, text) in names)
                definedNames.Add(new XElement(ns + "definedName", new XAttribute("name", name), new XAttribute("localSheetId", 0), text));
            entry.Delete();
            using var target = zip.CreateEntry(workbookPath).Open();
            xml.Save(target);
        }
        return package.ToArray();
    }

    private static string[] NamesIn(byte[] workbook)
    {
        using var zip = new ZipArchive(new MemoryStream(workbook), ZipArchiveMode.Read);
        XDocument xml;
        using (var stream = zip.GetEntry("xl/workbook.xml")!.Open()) xml = XDocument.Load(stream);
        return [.. xml.Descendants(xml.Root!.Name.Namespace + "definedName").Select(e => (string)e.Attribute("name")!)];
    }

    private sealed class ZeroStream(long length, bool seekable) : Stream
    {
        private long _position;
        public override bool CanRead => true;
        public override bool CanSeek => seekable;
        public override bool CanWrite => false;
        public override long Length => seekable ? length : throw new NotSupportedException();
        public override long Position { get => _position; set => throw new NotSupportedException(); }

        public override int Read(byte[] buffer, int offset, int count)
        {
            Assert.That(seekable, Is.False, "A seekable oversized stream must be refused before reading.");
            var read = (int)Math.Min(count, length - _position);
            Array.Clear(buffer, offset, read);
            _position += read;
            return read;
        }

        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }

    private static void Check(bool result, string label) => Assert.That(result, Is.True, label);
}
