using System.IO;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using CellTrace.Domain.Workbooks;
using CellTrace.Infrastructure.Reports;
using CellTrace.Presentation.WebView;
using NUnit.Framework;

namespace CellTrace.Tests.Presentation;

public sealed partial class WorkbookTransferTests
{
    private static readonly JsonSerializerOptions WebJson = new(JsonSerializerDefaults.Web);

    [Test]
    public void PreservesSheetMetadataAndCellOrderAcrossChunkBoundaries()
    {
        var cells = Enumerable.Range(1, 4_001).Select(i => CreateCell($"A{i}", $"値 {i}")).ToArray();
        var source = new WorkbookSnapshot("サンプル.xlsx",
            [new("データ", cells, ["B1:C2"]), new("非表示", [], [], IsHidden: true)], []);

        using var header = JsonDocument.Parse(WorkbookTransfer.CreateHeader(source));
        var sheets = header.RootElement.GetProperty("workbook").GetProperty("sheets");
        var counts = header.RootElement.GetProperty("cellCounts");
        Assert.That(counts[0].GetInt32(), Is.EqualTo(4_001));
        Assert.That(counts[1].GetInt32(), Is.EqualTo(0));
        Assert.That(sheets[0].GetProperty("cells").GetArrayLength(), Is.EqualTo(0));
        Assert.That(sheets[0].GetProperty("mergedRanges")[0].GetString(), Is.EqualTo("B1:C2"));
        Assert.That(sheets[1].GetProperty("isHidden").GetBoolean(), Is.True);

        var (firstJson, firstCount) = WorkbookTransfer.CreateChunk(cells, 0);
        Assert.That(firstCount, Is.EqualTo(4_000));
        using var page = JsonDocument.Parse(firstJson);
        Assert.That(page.RootElement[3_999].GetProperty("address").GetString(), Is.EqualTo("A4000"));
        var (lastJson, lastCount) = WorkbookTransfer.CreateChunk(cells, firstCount);
        Assert.That(lastCount, Is.EqualTo(1));
        using var remainder = JsonDocument.Parse(lastJson);
        Assert.That(remainder.RootElement[0].GetProperty("address").GetString(), Is.EqualTo("A4001"));
        Assert.That(remainder.RootElement[0].GetProperty("value").GetString(), Is.EqualTo("値 4001"));
        // Enum values keep the JSON names the viewer reads (workbook-types.d.ts).
        Assert.That(remainder.RootElement[0].GetProperty("valueType").GetString(), Is.EqualTo("Text"));
        Assert.That(remainder.RootElement[0].GetProperty("valueState").GetString(), Is.EqualTo("input"));
        var review = new FormulaReviewFinding("A1", FormulaReviewKind.ManualNumber, "=A2", "A0", "A2");
        Assert.That(JsonSerializer.Serialize(review, WebJson), Does.Contain("\"kind\":\"manualNumber\""));
        var note = new CellAnnotation(AnnotationKind.Note, null, "x");
        Assert.That(JsonSerializer.Serialize(note, WebJson), Does.Contain("\"kind\":\"note\""));
        Assert.That(JsonSerializer.Serialize(
            CreateCell("A1", "x") with { ValueState = CellValueState.MissingCache }, WebJson), Does.Contain("\"valueState\":\"missingCache\""));
    }

    [Test]
    public void CellContractOmitsNullsAndKeepsWireEnumNames()
    {
        var input = CreateCell("A1", "text");
        var formula = new CellSnapshot("A2", "=A1", null, CellValueType.Blank, CellValueState.MissingCache, "", 0);

        using var cells = JsonDocument.Parse(WorkbookTransfer.CreateChunk([input, formula], 0).Json);
        Assert.That(cells.RootElement[0].GetProperty("valueType").GetString(), Is.EqualTo("Text"));
        Assert.That(cells.RootElement[0].TryGetProperty("formula", out _), Is.False);
        Assert.That(cells.RootElement[1].GetProperty("valueType").GetString(), Is.EqualTo("Blank"));
        Assert.That(cells.RootElement[1].GetProperty("valueState").GetString(), Is.EqualTo("missingCache"));
        Assert.That(cells.RootElement[1].GetProperty("formula").GetString(), Is.EqualTo("=A1"));
        Assert.That(cells.RootElement[1].TryGetProperty("value", out _), Is.False);
    }

    [Test]
    public void WorkbookContractPreservesMetadataAndOmitsDefaultOperandFlags()
    {
        var analysis = new FormulaAnalysis(
            [new("Data", "A1", 1, 1, 1, 1), new(Alias: "Tax", Literal: "0.1")], [],
            [new(1, 2, "Data", "A1", null), new(4, 3, null, null, "0.1", AcceptsText: true, LinkOnly: true)]);
        var cell = new CellSnapshot("A2", "=A1*Tax", "2", CellValueType.Number, CellValueState.Cached, "", 0,
            Analysis: analysis, Style: 0);
        var sheet = new SheetSnapshot("Data", [cell], [],
            ReviewFindings: [new("A2", FormulaReviewKind.FormulaMismatch, "=A1", "A1", "A3")],
            Tables: [new("Sales", [new("Amount", "A2:A5")], 1, 5, 1, HasHeader: true, HasTotals: false)],
            DefaultColumnWidth: 13.5, ColumnWidths: [new(3, 5, 21, IsHidden: true)],
            CellStyles: [new(Fill: "#FFFF00", Bold: true)]);
        var workbook = new WorkbookSnapshot("sample.xlsx", [sheet], [new("Tax", null, "0.1")]);

        using var header = JsonDocument.Parse(WorkbookTransfer.CreateHeader(workbook));
        var wireWorkbook = header.RootElement.GetProperty("workbook");
        var wireSheet = wireWorkbook.GetProperty("sheets")[0];
        Assert.That(wireSheet.GetProperty("isHidden").GetBoolean(), Is.False);
        Assert.That(wireSheet.GetProperty("defaultColumnWidth").GetDouble(), Is.EqualTo(13.5));
        Assert.That(wireSheet.GetProperty("defaultColumnWidthIsOpenXml").GetBoolean(), Is.False);
        var columnWidth = wireSheet.GetProperty("columnWidths")[0];
        Assert.That(columnWidth.GetProperty("firstColumn").GetInt32(), Is.EqualTo(3));
        Assert.That(columnWidth.GetProperty("lastColumn").GetInt32(), Is.EqualTo(5));
        Assert.That(columnWidth.GetProperty("width").GetDouble(), Is.EqualTo(21));
        Assert.That(columnWidth.GetProperty("isHidden").GetBoolean(), Is.True);
        var cellStyle = wireSheet.GetProperty("cellStyles")[0];
        Assert.That(cellStyle.GetProperty("fill").GetString(), Is.EqualTo("#FFFF00"));
        Assert.That(cellStyle.GetProperty("bold").GetBoolean(), Is.True);
        Assert.That(cellStyle.TryGetProperty("fontColor", out _), Is.False, "a plain font colour is left out");
        Assert.That(wireWorkbook.GetProperty("defaultFontName").GetString(), Is.EqualTo("Calibri"));
        Assert.That(wireWorkbook.GetProperty("defaultFontSize").GetDouble(), Is.EqualTo(11));
        Assert.That(wireSheet.GetProperty("reviewFindings")[0].GetProperty("kind").GetString(), Is.EqualTo("formulaMismatch"));
        Assert.That(wireSheet.GetProperty("tables")[0].GetProperty("columns")[0].GetProperty("address").GetString(), Is.EqualTo("A2:A5"));
        Assert.That(wireWorkbook.GetProperty("names")[0].TryGetProperty("sheetScope", out _), Is.False);

        using var cells = JsonDocument.Parse(WorkbookTransfer.CreateChunk([cell], 0).Json);
        Assert.That(cells.RootElement[0].GetProperty("style").GetInt32(), Is.EqualTo(0));
        var wireAnalysis = cells.RootElement[0].GetProperty("analysis");
        var refs = wireAnalysis.GetProperty("refs");
        Assert.That(refs[0].GetProperty("sheet").GetString(), Is.EqualTo("Data"));
        Assert.That(refs[1].GetProperty("literal").GetString(), Is.EqualTo("0.1"));
        Assert.That(refs[1].TryGetProperty("sheet", out _), Is.False);
        var operands = wireAnalysis.GetProperty("operands");
        Assert.That(operands[0].TryGetProperty("acceptsText", out _), Is.False);
        Assert.That(operands[0].TryGetProperty("linkOnly", out _), Is.False);
        Assert.That(operands[1].GetProperty("acceptsText").GetBoolean(), Is.True);
        Assert.That(operands[1].GetProperty("linkOnly").GetBoolean(), Is.True);

        using var review = JsonDocument.Parse(FormulaReviewCache.CreatePayload(workbook));
        Assert.That(review.RootElement[0].GetProperty("name").GetString(), Is.EqualTo("Data"));
        Assert.That(review.RootElement[0].GetProperty("findings")[0].GetProperty("address").GetString(), Is.EqualTo("A2"));

        using var html = new MemoryStream();
        InteractiveWorkbookReport.Render(html, workbook, includeReview: true);
        var reportData = ReportData().Match(Encoding.UTF8.GetString(html.ToArray()));
        Assert.That(reportData.Success, Is.True);
        using var report = JsonDocument.Parse(reportData.Groups[1].Value);

        // CI compiles this fixture against the declarations generated from C#.
        var fixture = JsonSerializer.Serialize(new
        {
            header = header.RootElement,
            cells = cells.RootElement,
            review = review.RootElement,
            report = report.RootElement
        });
        File.WriteAllText(Path.Combine(AppContext.BaseDirectory, "workbook-wire-fixture.json"), fixture);
    }

    [Test]
    public void BoundsLargeValuesBySerializedLengthAndKeepsLiteralText()
    {
        var text = new string('x', 700_000) + " 確認 <合計> \"税込\"";
        var cells = new[] { CreateCell("A1", text), CreateCell("A2", text), CreateCell("A3", text) };
        var (firstJson, firstCount) = WorkbookTransfer.CreateChunk(cells, 0);

        Assert.That(firstCount, Is.EqualTo(2));
        Assert.That(firstJson.Length <= WorkbookTransfer.CellChunkLength, Is.True);
        Assert.That(firstJson, Does.Not.Contain("<合計>"));
        // Japanese stays readable instead of growing as \uXXXX; quotes and angle brackets stay escaped.
        Assert.That(firstJson, Does.Contain(" 確認 "));
        Assert.That(firstJson, Does.Not.Contain("\"税込\""));
        using var json = JsonDocument.Parse(firstJson);
        Assert.That(json.RootElement[1].GetProperty("value").GetString(), Is.EqualTo(text));
        Assert.That(WorkbookTransfer.CreateChunk(cells, 2).Count, Is.EqualTo(1));
        Assert.Throws<NotSupportedException>(() => WorkbookTransfer.CreateChunk(
            [CreateCell("A1", new string('x', WorkbookTransfer.CellChunkLength))], 0));
    }

    private static CellSnapshot CreateCell(string address, string value) =>
        new(address, null, value, CellValueType.Text, CellValueState.Input, "", 0);

    [GeneratedRegex("""<script type="application/json" id="celltrace-report-data">([^<]+)</script>""")]
    private static partial Regex ReportData();
}
