using System.IO;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text.Json;
using System.Xml.Linq;
using CellTrace.Application.Workbooks;
using CellTrace.Domain.Workbooks;
using CellTrace.Infrastructure.Excel;
using ClosedXML.Excel;
using Xunit;

namespace CellTrace.Tests.Infrastructure;

public sealed class WorkbookReaderTests
{
    [Fact]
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
            Assert.Equal("3000000000.0%", outCell.FormattedValue);
            Assert.Null(data.Cells.Single(c => c.Address == "C7").FormattedValue);
            var input = result.Sheets.Single(s => s.Name == "入力");
            Check(input.Cells.Single(c => c.Address == "D8") is { Value: "120", ValueState: CellValueState.Input }, "input");
            Check(input.MergedRanges.Single().Contains("A1:B1"), "merge");
            Check(result.Names.Any(n => n.Name == "Target" && n.SheetScope == null), "workbook scope");
            Check(result.Names.Any(n => n.Name == "Target" && n.SheetScope == "入力"), "sheet scope");
            var table = Assert.Single(result.Sheets.Single(s => s.Name == "テーブル").Tables!);
            Assert.Equal("FixtureDetails", table.Name);
            Assert.Equal(["C4:C5", "D4:D5"], table.Columns.Select(c => c.Address));
            Assert.Equal(["数量", "金額"], table.Columns.Select(c => c.Name));
            Check(before.SequenceEqual(SHA256.HashData(File.ReadAllBytes(filename))), "source unchanged");
            Console.WriteLine("PASS: formulas, saved cache, zero, missing cache, input, merged range, names, source unchanged.");
        }
        finally
        {
            if (File.Exists(filename)) File.Delete(filename);
        }
    }

    [Fact]
    public void BundledSampleHasExpectedTotalsAndNamedRange()
    {
        var workbook = new ClosedXmlWorkbookReader().Read(Path.Combine(AppContext.BaseDirectory, "samples", "SalesSample.xlsx"));
        Assert.Equal(4, workbook.Sheets.Length);
        Assert.Equal(["作業用"], workbook.Sheets.Where(sheet => sheet.IsHidden).Select(sheet => sheet.Name));
        Assert.Contains(workbook.Names, n => n.Name == "SalesAmounts" && n.SheetScope is null);
        var summary = workbook.Sheets[0];
        Assert.Contains("INDIRECT", Assert.Single(summary.Cells.Single(c => c.Address == "B16").Analysis!.UnresolvedReferences!));
        Assert.Null(summary.Cells.Single(c => c.Address == "B17").Analysis!.UnresolvedReferences);
        var sampleError = summary.Cells.Single(c => c.Address == "B15");
        Assert.Equal((CellValueType.Error, CellValueState.Cached, "#DIV/0!"), (sampleError.ValueType, sampleError.ValueState, sampleError.Value));
        var sampleMissing = workbook.Sheets.Single(s => s.Name == "設定").Cells.Single(c => c.Address == "B6");
        Assert.Equal("=B3+1", sampleMissing.Formula);
        Assert.Equal(CellValueState.MissingCache, sampleMissing.ValueState);
        Assert.Null(sampleMissing.Value);
        var structured = summary.Cells.Single(c => c.Address == "B10").Analysis!;
        Assert.True(structured.HasStaticSumRanges);
        Assert.Equal("E4:E7", Assert.Single(structured.Refs).Addr);
        foreach (var (cell, expected) in new[] { ("B11", "E8"), ("B12", "E3"), ("B13", "E3:E8") })
            Assert.Equal(expected, Assert.Single(summary.Cells.Single(c => c.Address == cell).Analysis!.Refs).Addr);
        var totalCell = workbook.Sheets[1].Cells.Single(c => c.Address == "E8");
        Assert.Equal("E4:E7", Assert.Single(totalCell.Analysis!.Refs).Addr);
        Assert.Equal("11240", summary.Cells.Single(c => c.Address == "B3").Value);
        var rowFormula = workbook.Sheets[1].Cells.Single(c => c.Address == "E7");
        Assert.Equal("600", rowFormula.Value);
        Assert.Equal(["C7", "D7"], rowFormula.Analysis!.Refs.Select(r => r.Addr!).ToArray());
        Assert.Equal("12364", summary.Cells.Single(c => c.Address == "B5").Value);
        Assert.Equal("9600", summary.Cells.Single(c => c.Address == "B9").Value);
        var table = Assert.Single(workbook.Sheets[1].Tables!);
        Assert.Equal("SalesDetails", table.Name);
        Assert.Equal(new TableColumnSnapshot("小計（円）", "E4:E7"), table.Columns[4]);
        var sum = summary.Cells.Single(c => c.Address == "B9").Analysis!;
        Assert.True(sum.HasStaticSumRanges);
        Assert.Equal(["E4:E5", "E7"], sum.Refs.Select(r => r.Addr));
        File.WriteAllText(Path.Combine(AppContext.BaseDirectory, "sales-snapshot.json"),
            JsonSerializer.Serialize(workbook, new JsonSerializerOptions(JsonSerializerDefaults.Web)));
    }

    [Fact]
    public void ReadsWorkbookKeptOpenForWritingByAnotherProgram()
    {
        var filename = Path.Combine(Path.GetTempPath(), $"CellTrace-{Guid.NewGuid():N}.xlsx");
        try
        {
            File.Copy(Path.Combine(AppContext.BaseDirectory, "samples", "SalesSample.xlsx"), filename);
            // Excel holds an open workbook with write access and lets others only read it.
            using var excel = new FileStream(filename, FileMode.Open, FileAccess.ReadWrite, FileShare.Read);

            var workbook = new ClosedXmlWorkbookReader().Read(filename);

            Assert.Equal(4, workbook.Sheets.Length);
        }
        finally
        {
            if (File.Exists(filename)) File.Delete(filename);
        }
    }

    [Fact]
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

            Assert.Equal(Path.GetFileName(filename), workbook.FileName);
            Assert.Equal(4, workbook.Sheets.Length);
            Assert.Contains(workbook.Sheets[0].Cells, c => c.Formula is not null);
            Assert.Equal(before, SHA256.HashData(File.ReadAllBytes(filename)));
        }
        finally
        {
            if (File.Exists(filename)) File.Delete(filename);
        }
    }

    [Fact]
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

    [Fact]
    public void RejectsOversizedFileBeforeOrWhileCopyingIt()
    {
        var reader = new ClosedXmlWorkbookReader();
        // A seekable stream is refused from its length without being read.
        Assert.Throws<WorkbookNotSupportedException>(() =>
            reader.Read(() => new ZeroStream(WorkbookLimits.MaximumFileBytes + 1, seekable: true), "large.xlsx"));
        Assert.Throws<WorkbookNotSupportedException>(() =>
            reader.Read(() => new ZeroStream(WorkbookLimits.MaximumFileBytes + 1, seekable: false), "large.xlsx"));
    }

    [Fact]
    public void ExplainsPasswordProtectedAndBrokenFilesInJapanese()
    {
        var reader = new ClosedXmlWorkbookReader();
        // Encrypted .xlsx files and legacy .xls files start with the OLE compound file signature.
        byte[] compound = [0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1, 0, 0, 0, 0];
        var encrypted = Assert.Throws<WorkbookNotSupportedException>(() =>
            reader.Read(() => new MemoryStream(compound), "protected.xlsx"));
        Assert.Contains("パスワード", encrypted.Message);

        var broken = Assert.Throws<WorkbookNotSupportedException>(() =>
            reader.Read(() => new MemoryStream("not a workbook"u8.ToArray()), "broken.xlsx"));
        Assert.Contains("壊れている", broken.Message);
    }

    [Fact]
    public void StopsReadingWhenCancelled()
    {
        using var cancel = new CancellationTokenSource();
        cancel.Cancel();
        Assert.ThrowsAny<OperationCanceledException>(() => new ClosedXmlWorkbookReader().Read(
            Path.Combine(AppContext.BaseDirectory, "samples", "SalesSample.xlsx"), cancel.Token));
    }

    private sealed class ZeroStream(long length, bool seekable) : Stream
    {
        private long position;
        public override bool CanRead => true;
        public override bool CanSeek => seekable;
        public override bool CanWrite => false;
        public override long Length => seekable ? length : throw new NotSupportedException();
        public override long Position { get => position; set => throw new NotSupportedException(); }

        public override int Read(byte[] buffer, int offset, int count)
        {
            Assert.False(seekable, "A seekable oversized stream must be refused before reading.");
            var read = (int)Math.Min(count, length - position);
            Array.Clear(buffer, offset, read);
            position += read;
            return read;
        }

        public override void Flush() { }
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
        public override void Write(byte[] buffer, int offset, int count) => throw new NotSupportedException();
    }

    private static void Check(bool result, string label) => Assert.True(result, label);
}
