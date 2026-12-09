using System.Text.Json;
using CellTrace.Domain.Workbooks;
using CellTrace.Presentation.WebView;
using Xunit;

namespace CellTrace.Tests.Presentation;

public sealed class WorkbookTransferTests
{
    [Fact]
    public void PreservesSheetMetadataAndCellOrderAcrossChunkBoundaries()
    {
        var cells = Enumerable.Range(1, 4_001).Select(i => CreateCell($"A{i}", $"値 {i}")).ToArray();
        var source = new WorkbookSnapshot("サンプル.xlsx",
            [new("データ", cells, ["B1:C2"]), new("非表示", [], [], IsHidden: true)], []);

        using var header = JsonDocument.Parse(WorkbookTransfer.CreateHeader(source));
        var sheets = header.RootElement.GetProperty("workbook").GetProperty("sheets");
        var counts = header.RootElement.GetProperty("cellCounts");
        Assert.Equal(4_001, counts[0].GetInt32());
        Assert.Equal(0, counts[1].GetInt32());
        Assert.Equal(0, sheets[0].GetProperty("cells").GetArrayLength());
        Assert.Equal("B1:C2", sheets[0].GetProperty("mergedRanges")[0].GetString());
        Assert.True(sheets[1].GetProperty("isHidden").GetBoolean());

        var first = WorkbookTransfer.CreateChunk(cells, 0);
        Assert.Equal(4_000, first.Count);
        using var page = JsonDocument.Parse(first.Json);
        Assert.Equal("A4000", page.RootElement[3_999].GetProperty("address").GetString());
        var last = WorkbookTransfer.CreateChunk(cells, first.Count);
        Assert.Equal(1, last.Count);
        using var remainder = JsonDocument.Parse(last.Json);
        Assert.Equal("A4001", remainder.RootElement[0].GetProperty("address").GetString());
        Assert.Equal("値 4001", remainder.RootElement[0].GetProperty("value").GetString());
        // Enum values keep the JSON names the viewer reads (workbook-types.d.ts).
        Assert.Equal("Text", remainder.RootElement[0].GetProperty("valueType").GetString());
        Assert.Equal("input", remainder.RootElement[0].GetProperty("valueState").GetString());
        var review = new FormulaReviewFinding("A1", FormulaReviewKind.ManualNumber, "=A2", "A0", "A2");
        Assert.Contains("\"kind\":\"manualNumber\"", JsonSerializer.Serialize(review, new JsonSerializerOptions(JsonSerializerDefaults.Web)));
        var note = new CellAnnotation(AnnotationKind.Note, null, "x");
        Assert.Contains("\"kind\":\"note\"", JsonSerializer.Serialize(note, new JsonSerializerOptions(JsonSerializerDefaults.Web)));
        Assert.Contains("\"valueState\":\"missingCache\"", JsonSerializer.Serialize(
            CreateCell("A1", "x") with { ValueState = CellValueState.MissingCache }, new JsonSerializerOptions(JsonSerializerDefaults.Web)));
    }

    [Fact]
    public void BoundsLargeValuesBySerializedLengthAndKeepsLiteralText()
    {
        var text = new string('x', 700_000) + " 確認 <合計> \"税込\"";
        var cells = new[] { CreateCell("A1", text), CreateCell("A2", text), CreateCell("A3", text) };
        var first = WorkbookTransfer.CreateChunk(cells, 0);

        Assert.Equal(2, first.Count);
        Assert.True(first.Json.Length <= WorkbookTransfer.CellChunkLength);
        Assert.DoesNotContain("<合計>", first.Json);
        // Japanese stays readable instead of growing as \uXXXX; quotes and angle brackets stay escaped.
        Assert.Contains(" 確認 ", first.Json);
        Assert.DoesNotContain("\"税込\"", first.Json);
        using var json = JsonDocument.Parse(first.Json);
        Assert.Equal(text, json.RootElement[1].GetProperty("value").GetString());
        Assert.Equal(1, WorkbookTransfer.CreateChunk(cells, 2).Count);
        Assert.Throws<NotSupportedException>(() => WorkbookTransfer.CreateChunk(
            [CreateCell("A1", new string('x', WorkbookTransfer.CellChunkLength))], 0));
    }

    private static CellSnapshot CreateCell(string address, string value) =>
        new(address, null, value, CellValueType.Text, CellValueState.Input, "", 0);
}
