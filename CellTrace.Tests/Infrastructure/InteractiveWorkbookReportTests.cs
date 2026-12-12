using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using CellTrace.Application.Workbooks;
using CellTrace.Domain.Workbooks;
using CellTrace.Infrastructure.Excel;
using CellTrace.Infrastructure.Reports;
using ClosedXML.Excel;
using NUnit.Framework;

namespace CellTrace.Tests.Infrastructure;

public sealed partial class InteractiveWorkbookReportTests
{
    [Test]
    public async Task EmbedsOnlySelectedSheetDataAndAllowsOnlyTrustedOfflineViewerAssets()
    {
        const string text = "</script><img src=https://example.invalid/pixel onerror=alert(1)> 値 & \"";
        var workbook = new WorkbookSnapshot(@"C:\private-location\サンプル.xlsx",
        [
            new("公開", [
                new("A1", null, text, CellValueType.Text, CellValueState.Input, "", 0,
                    Annotations: [new(AnnotationKind.Note, "AUTHOR-NOT-EXPORTED", "NOTE-NOT-EXPORTED")]),
                new("A2", "='内部'!A1", "42", CellValueType.Number, CellValueState.Cached, "", 0,
                    Analysis: new([new("内部", "A1", 1, 1, 1, 1)], [])),
                // A note on an empty cell: the report leaves out the note and so the cell.
                new("C9", null, null, CellValueType.Blank, CellValueState.Blank, "", 0,
                    Annotations: [new(AnnotationKind.Comment, null, "EMPTY-CELL-NOTE")])
            ], ["B1:C2"], ReviewFindings: [new("A2", FormulaReviewKind.FormulaMismatch, "OLD-REVIEW", "0", "0")],
                Tables: [new("TABLE-NOT-EXPORTED", [new("列", "A1:A2")], 1, 2, 1, true, false)]),
            new("内部", [new("A1", null, "HIDDEN-SHEET-VALUE", CellValueType.Text, CellValueState.Input, "", 0)], [], IsHidden: true)
        ], [new("UnrelatedName", null, "SECRET-NAMED-VALUE")]);

        var directory = Directory.CreateTempSubdirectory("CellTrace-interactive-");
        var path = Path.Combine(directory.FullName, "viewer.html");
        try
        {
            var report = new ExportWorkbookReport(new HtmlWorkbookReportWriter(), new ReviewWorkbook(new FormulaPatternReview()));
            await report.ExecuteAsync(path, workbook);
            var bytes = File.ReadAllBytes(path);
            Assert.That(bytes.AsSpan().StartsWith(Encoding.UTF8.Preamble), Is.False);
            var html = new UTF8Encoding(encoderShouldEmitUTF8Identifier: false, throwOnInvalidBytes: true).GetString(bytes);
            Assert.That(html, Does.Not.Contain(text));
            Assert.That(html, Does.Not.Contain("<img src="));
            Assert.That(html, Does.Not.Contain("HIDDEN-SHEET-VALUE"));
            Assert.That(html, Does.Not.Contain("SECRET-NAMED-VALUE"));
            Assert.That(html, Does.Not.Contain("NOTE-NOT-EXPORTED"));
            Assert.That(html, Does.Not.Contain("AUTHOR-NOT-EXPORTED"));
            Assert.That(html, Does.Not.Contain("EMPTY-CELL-NOTE"));
            Assert.That(html, Does.Not.Contain("TABLE-NOT-EXPORTED"));
            Assert.That(html, Does.Not.Contain("OLD-REVIEW"));
            Assert.That(html, Does.Not.Contain("private-location"));
            Assert.That(html, Does.Not.Contain("celltrace:workbook-drop"));
            Assert.That(html, Does.Not.Contain("beginWorkbookTransfer"));
            Assert.That(html, Does.Not.Contain("<script src="));
            Assert.That(html, Does.Contain("id=\"formula-list-panel\""));
            Assert.That(html, Does.Match("""<div class="bar"><div class="bar-row"><form id="jump".*?</form>\s*<div class="sheet-tools"><button id="formula-results-open"[^>]*>.*?</button><details class="sheet-legend">"""));
            Assert.That(html, Does.Match("""<div class="sheet-row">.*?<div id="tabs"[^>]*></div><div id="status" class="status"></div><button [^>]*id="workbook-view-formulas"[^>]*>数式一覧</button></div>"""));
            Assert.That(html, Does.Match("""<div class="selection-toolbar"><strong id="selected"[^>]*></strong>\s*<div class="cell-actions">"""));
            Assert.That(html, Does.Contain("<html lang=\"ja\" class=\"celltrace-report\">"));
            Assert.That(html, Does.Contain(".celltrace-report :is(#sheet-scroll,#formula-list-scroll"));
            Assert.That(html, Does.Contain("function showFormulaList()"));
            Assert.That(html, Does.Not.Contain("<link rel=\"stylesheet\""));
            // Non-ASCII text is embedded as is, while the data still cannot close its element.
            Assert.That(html, Does.Contain("\"name\":\"公開\""));
            Assert.That(html, Does.Contain("\\u003C/script\\u003E"));
            var csp = ContentSecurityPolicy().Match(html).Groups[1].Value;
            Assert.That(csp, Does.Contain("default-src 'none'"));
            Assert.That(csp, Does.Contain("form-action 'none'"));
            // The stylesheet's icons are data: images (masks); nothing else may load.
            Assert.That(csp, Does.Contain("img-src data:;"));
            Assert.That(csp, Does.Not.Contain("'unsafe-inline'"));
            var assets = InlineAsset().Matches(html);
            Assert.That(assets.Count >= 3, Is.True);
            foreach (Match asset in assets)
            {
                var hash = Convert.ToBase64String(SHA256.HashData(Encoding.UTF8.GetBytes(asset.Groups[2].Value)));
                Assert.That(csp, Does.Contain($"'sha256-{hash}'"));
            }

            using (var payload = ParsePayload(html))
            {
                var reportBook = payload.RootElement.GetProperty("workbook");
                Assert.That(reportBook.GetProperty("fileName").GetString(), Is.EqualTo("サンプル.xlsx"));
                Assert.That(payload.RootElement.GetProperty("includeReview").GetBoolean(), Is.False);
                var sheet = Enumerable.Single(reportBook.GetProperty("sheets").EnumerateArray());
                Assert.That(sheet.GetProperty("name").GetString(), Is.EqualTo("公開"));
                Assert.That(sheet.GetProperty("mergedRanges")[0].GetString(), Is.EqualTo("B1:C2"));
                Assert.That(sheet.GetProperty("cells")[0].GetProperty("value").GetString(), Is.EqualTo(text));
                Assert.That(sheet.GetProperty("cells")[1].GetProperty("value").GetString(), Is.EqualTo("42"));
                Assert.That(sheet.GetProperty("cells")[0].TryGetProperty("annotations", out _), Is.False);
                Assert.That(sheet.GetProperty("cells").GetArrayLength(), Is.EqualTo(2));
            }

            var sample = new ClosedXmlWorkbookReader().Read(Path.Combine(AppContext.BaseDirectory, "samples", "SalesSample.xlsx"));
            await report.ExecuteAsync(path, sample, new(WorkbookReportScope.SelectedSheets, true, ["売上明細"]));
            using var reviewed = ParsePayload(File.ReadAllText(path));
            Assert.That(reviewed.RootElement.GetProperty("includeReview").GetBoolean(), Is.True);
            var reviewedSheet = Enumerable.Single(reviewed.RootElement.GetProperty("workbook").GetProperty("sheets").EnumerateArray());
            Assert.That(reviewedSheet.GetProperty("reviewFindings").EnumerateArray().Any(result => result.GetProperty("address").GetString() == "I5"), Is.True);
            Assert.That(Directory.EnumerateFiles(directory.FullName).Any(candidate => candidate.EndsWith(".tmp", StringComparison.Ordinal)), Is.False);
        }
        finally
        {
            File.Delete(path);
            directory.Delete();
        }
    }

    [Test]
    public async Task RespectsSheetSelectionAndDoesNotModifyTheExcelFile()
    {
        var directory = Directory.CreateTempSubdirectory("CellTrace-export-");
        var sourcePath = Path.Combine(directory.FullName, "sample.xlsx");
        var reportPath = Path.Combine(directory.FullName, "report.html");
        try
        {
            using (var fixture = new XLWorkbook())
            {
                var summary = fixture.AddWorksheet("集計");
                var inputs = fixture.AddWorksheet("入力 & 内部");
                fixture.AddWorksheet("空シート");
                inputs.Visibility = XLWorksheetVisibility.VeryHidden;
                inputs.Cell("A2").Value = "PRIVATE-VALUE";
                summary.Cell("A1").FormulaA1 = "'入力 & 内部'!A2";
                fixture.SaveAs(sourcePath);
            }

            var original = File.ReadAllBytes(sourcePath);
            var workbook = new ClosedXmlWorkbookReader().Read(sourcePath);
            var export = new ExportWorkbookReport(new HtmlWorkbookReportWriter(), new ReviewWorkbook(new FormulaPatternReview()));
            File.WriteAllText(reportPath, "old report");
            await export.ExecuteAsync(reportPath, workbook, new(WorkbookReportScope.AllSheets));
            var allHtml = File.ReadAllText(reportPath);
            using (var all = ParsePayload(allHtml))
            {
                Assert.That(SheetNames(all), Is.EqualTo(["集計", "入力 & 内部", "空シート"]));
                Assert.That(allHtml, Does.Contain("PRIVATE-VALUE"));
                Assert.That(allHtml, Does.Not.Contain("old report"));
            }

            await export.ExecuteAsync(reportPath, workbook);
            var visibleHtml = File.ReadAllText(reportPath);
            using (var visible = ParsePayload(visibleHtml))
            {
                Assert.That(SheetNames(visible), Is.EqualTo(["集計", "空シート"]));
                Assert.That(visibleHtml, Does.Not.Contain("PRIVATE-VALUE"));
                var formula = visible.RootElement.GetProperty("workbook").GetProperty("sheets")[0]
                    .GetProperty("cells")[0].GetProperty("formula").GetString();
                Assert.That(formula, Does.Contain("!A2"));
            }

            await export.ExecuteAsync(reportPath, workbook, new(WorkbookReportScope.SelectedSheets, SheetNames: ["入力 & 内部"]));
            var selectedHtml = File.ReadAllText(reportPath);
            using (var selected = ParsePayload(selectedHtml))
            {
                Assert.That(SheetNames(selected), Is.EqualTo(["入力 & 内部"]));
                Assert.That(selectedHtml, Does.Contain("PRIVATE-VALUE"));
            }

            await export.ExecuteAsync(reportPath, workbook, new(StartCell: new("集計", "A1")));
            using (var opened = ParsePayload(File.ReadAllText(reportPath)))
            {
                var start = opened.RootElement.GetProperty("startCell");
                Assert.That(start.GetProperty("sheet").GetString(), Is.EqualTo("集計"));
                Assert.That(start.GetProperty("address").GetString(), Is.EqualTo("A1"));
            }

            await export.ExecuteAsync(reportPath, workbook, new(StartCell: new("入力 & 内部", "A2")));
            using (var outside = ParsePayload(File.ReadAllText(reportPath)))
                Assert.That(outside.RootElement.TryGetProperty("startCell", out _), Is.False,
                    "a cell on a sheet left out has nothing to open on");
            await export.ExecuteAsync(reportPath, workbook, new(WorkbookReportScope.SelectedSheets, SheetNames: ["入力 & 内部"]));

            await Assert.ThatAsync(() =>
                export.ExecuteAsync(reportPath, workbook, new(WorkbookReportScope.SelectedSheets, SheetNames: [])), Throws.TypeOf<ArgumentException>());
            await Assert.ThatAsync(() =>
                export.ExecuteAsync(reportPath, workbook, new(WorkbookReportScope.SelectedSheets, SheetNames: ["集計", "不存在"])), Throws.TypeOf<ArgumentException>());
            await Assert.ThatAsync(() => export.ExecuteAsync(sourcePath, workbook), Throws.TypeOf<NotSupportedException>());
            Assert.That(File.ReadAllText(reportPath), Is.EqualTo(selectedHtml));
            Assert.That(File.ReadAllBytes(sourcePath), Is.EqualTo(original));
            Assert.That(Directory.EnumerateFiles(directory.FullName, "*.tmp"), Is.Empty);
        }
        finally
        {
            File.Delete(sourcePath);
            File.Delete(reportPath);
            directory.Delete();
        }
    }

    [Test]
    public void StreamsLargePayloadInBoundedWrites()
    {
        var value = new string('X', 4096);
        var cells = Enumerable.Range(1, 1024)
            .Select(row => new CellSnapshot($"A{row}", null, value, CellValueType.Text, CellValueState.Input, "", 0))
            .ToArray();
        var workbook = new WorkbookSnapshot("large.xlsx", [new("Sheet1", cells, [])], []);
        using var stream = new WriteTrackingStream();

        InteractiveWorkbookReport.Render(stream, workbook, includeReview: false);

        Assert.That(stream.Length > value.Length * cells.Length, Is.True);
        Assert.That(stream.LargestWrite, Is.InRange(1, 1024 * 1024));
    }

    private sealed class WriteTrackingStream : Stream
    {
        private long _length;

        public int LargestWrite { get; private set; }
        public override bool CanRead => false;
        public override bool CanSeek => false;
        public override bool CanWrite => true;
        public override long Length => _length;
        public override long Position { get => _length; set => throw new NotSupportedException(); }

        public override void Write(byte[] buffer, int offset, int count) => Write(buffer.AsSpan(offset, count));

        public override void Write(ReadOnlySpan<byte> buffer)
        {
            _length += buffer.Length;
            LargestWrite = Math.Max(LargestWrite, buffer.Length);
        }

        public override void Flush() { }
        public override int Read(byte[] buffer, int offset, int count) => throw new NotSupportedException();
        public override long Seek(long offset, SeekOrigin origin) => throw new NotSupportedException();
        public override void SetLength(long value) => throw new NotSupportedException();
    }

    private static string[] SheetNames(JsonDocument payload) =>
        [.. payload.RootElement.GetProperty("workbook").GetProperty("sheets").EnumerateArray()
            .Select(sheet => sheet.GetProperty("name").GetString()!)];

    private static JsonDocument ParsePayload(string html) => JsonDocument.Parse(ReportData().Match(html).Groups[1].Value);

    [GeneratedRegex("""http-equiv="Content-Security-Policy" content="([^"]+)">""")]
    private static partial Regex ContentSecurityPolicy();

    [GeneratedRegex(@"<(script|style)>([\s\S]*?)</\1>")]
    private static partial Regex InlineAsset();

    [GeneratedRegex("""<script type="application/json" id="celltrace-report-data">([\s\S]*?)</script>""")]
    private static partial Regex ReportData();
}
