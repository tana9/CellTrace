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
    public async Task EmbedsTheWholeWorkbookAsTheAppShowsItAndAllowsOnlyTrustedOfflineViewerAssets()
    {
        const string text = "</script><img src=https://example.invalid/pixel onerror=alert(1)> 値 & \"";
        var workbook = new WorkbookSnapshot("サンプル.xlsx",
        [
            new("公開", [
                new("A1", null, text, CellValueType.Text, CellValueState.Input, "", 0,
                    Annotations: [new(AnnotationKind.Note, "NOTE-AUTHOR", "NOTE-TEXT")]),
                new("A2", "='内部'!A1", "42", CellValueType.Number, CellValueState.Cached, "", 0,
                    Analysis: new([new("内部", "A1", 1, 1, 1, 1)], [])),
                // A note on an empty cell shows on screen, so the report keeps the cell.
                new("C9", null, null, CellValueType.Blank, CellValueState.Blank, "", 0,
                    Annotations: [new(AnnotationKind.Comment, null, "EMPTY-CELL-NOTE")])
            ], ["B1:C2"], ReviewFindings: [new("A2", FormulaReviewKind.FormulaMismatch, "OLD-REVIEW", "0", "0")],
                Tables: [new("TABLE-NAME", [new("列", "A1:A2")], 1, 2, 1, true, false)]),
            new("内部", [new("A1", null, "HIDDEN-SHEET-VALUE", CellValueType.Text, CellValueState.Input, "", 0)], [], IsHidden: true)
        ], [new("NamedValue", null, "NAMED-VALUE")],
            ExternalBooks: [new(1, "外部.xlsx", @"C:\shared-folder", [new("Data", [new("B3", null, "EXTERNAL-VALUE", CellValueType.Text, CellValueState.Input, "", 0)])])]);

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
            // The review is run again for the report, as the app runs it, rather than trusting what came in.
            Assert.That(html, Does.Not.Contain("OLD-REVIEW"));
            Assert.That(html, Does.Not.Contain("celltrace:workbook-drop"));
            Assert.That(html, Does.Not.Contain("beginWorkbookTransfer"));
            Assert.That(html, Does.Not.Contain("<script src="));
            Assert.That(html, Does.Contain("id=\"formula-list-panel\""));
            Assert.That(html, Does.Contain("id=\"review-enabled\""));
            Assert.That(html, Does.Match("""<div class="bar"><div class="bar-row"><form id="jump".*?</form>\s*<div class="sheet-tools"><details class="sheet-legend">"""));
            Assert.That(html, Does.Match("""<div class="sheet-row">.*?<div id="tabs"[^>]*></div><div id="status" class="status"></div><button [^>]*id="workbook-view-formulas"[^>]*>数式一覧</button></div>"""));
            Assert.That(html, Does.Match("""<div class="selection-toolbar"><strong id="selected"[^>]*></strong>\s*<div class="cell-actions">"""));
            Assert.That(html, Does.Contain("<html lang=\"ja\" class=\"celltrace-report\">"));
            // The report fills the window as the app does, with the sheet and the formula list in place.
            Assert.That(html, Does.Contain("html.celltrace-report #sheet-scroll{flex:1;min-height:160px;max-height:none}"));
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

            using var payload = ParsePayload(html);
            Assert.That(payload.RootElement.EnumerateObject().Select(property => property.Name), Is.EqualTo(["workbook"]),
                "the report has no options: it holds the workbook and nothing else");
            var reportBook = payload.RootElement.GetProperty("workbook");
            Assert.That(reportBook.GetProperty("fileName").GetString(), Is.EqualTo("サンプル.xlsx"));
            Assert.That(SheetNames(payload), Is.EqualTo(["公開", "内部"]), "hidden sheets show on screen too");
            var sheet = reportBook.GetProperty("sheets")[0];
            Assert.That(sheet.GetProperty("mergedRanges")[0].GetString(), Is.EqualTo("B1:C2"));
            var cells = sheet.GetProperty("cells");
            Assert.That(cells.GetArrayLength(), Is.EqualTo(3));
            Assert.That(cells[0].GetProperty("value").GetString(), Is.EqualTo(text));
            Assert.That(cells[0].GetProperty("annotations")[0].GetProperty("text").GetString(), Is.EqualTo("NOTE-TEXT"));
            Assert.That(cells[0].GetProperty("annotations")[0].GetProperty("author").GetString(), Is.EqualTo("NOTE-AUTHOR"));
            Assert.That(cells[1].GetProperty("value").GetString(), Is.EqualTo("42"));
            Assert.That(cells[2].GetProperty("annotations")[0].GetProperty("text").GetString(), Is.EqualTo("EMPTY-CELL-NOTE"));
            Assert.That(sheet.GetProperty("tables")[0].GetProperty("name").GetString(), Is.EqualTo("TABLE-NAME"));
            Assert.That(reportBook.GetProperty("sheets")[1].GetProperty("cells")[0].GetProperty("value").GetString(),
                Is.EqualTo("HIDDEN-SHEET-VALUE"));
            Assert.That(reportBook.GetProperty("names")[0].GetProperty("refersTo").GetString(), Is.EqualTo("NAMED-VALUE"));
            var external = reportBook.GetProperty("externalBooks")[0];
            Assert.That(external.GetProperty("folder").GetString(), Is.EqualTo(@"C:\shared-folder"));
            Assert.That(external.GetProperty("sheets")[0].GetProperty("cells")[0].GetProperty("value").GetString(),
                Is.EqualTo("EXTERNAL-VALUE"));
            Assert.That(Directory.EnumerateFiles(directory.FullName).Any(candidate => candidate.EndsWith(".tmp", StringComparison.Ordinal)), Is.False);
        }
        finally
        {
            File.Delete(path);
            directory.Delete();
        }
    }

    [Test]
    public async Task CarriesTheFormulaReviewFindingsOfEverySheet()
    {
        var directory = Directory.CreateTempSubdirectory("CellTrace-review-");
        var path = Path.Combine(directory.FullName, "viewer.html");
        try
        {
            var sample = new ClosedXmlWorkbookReader().Read(Path.Combine(AppContext.BaseDirectory, "samples", "SalesSample.xlsx"));
            var review = new ReviewWorkbook(new FormulaPatternReview());
            await new ExportWorkbookReport(new HtmlWorkbookReportWriter(), review).ExecuteAsync(path, sample);
            using var reviewed = ParsePayload(File.ReadAllText(path));
            var sheets = reviewed.RootElement.GetProperty("workbook").GetProperty("sheets").EnumerateArray().ToArray();
            Assert.That(sheets.Select(sheet => sheet.GetProperty("name").GetString()), Is.EqualTo(sample.Sheets.Select(sheet => sheet.Name)));
            var sales = sheets.Single(sheet => sheet.GetProperty("name").GetString() == "売上明細");
            Assert.That(sales.GetProperty("reviewFindings").EnumerateArray().Any(result => result.GetProperty("address").GetString() == "I5"), Is.True);
            // The same findings the app's review shows on screen.
            var expected = review.Execute(sample).Sheets.Sum(sheet => sheet.ReviewFindings?.Length ?? 0);
            var found = sheets.Sum(sheet => sheet.TryGetProperty("reviewFindings", out var findings) ? findings.GetArrayLength() : 0);
            Assert.That(found, Is.EqualTo(expected));
            Assert.That(sheets.Sum(sheet => sheet.GetProperty("cells").GetArrayLength()),
                Is.EqualTo(sample.Sheets.Sum(sheet => sheet.Cells.Length)), "every cell the app shows, styled empty cells too");
        }
        finally
        {
            File.Delete(path);
            directory.Delete();
        }
    }

    [Test]
    public async Task ExportsEverySheetAndDoesNotModifyTheExcelFile()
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
            await export.ExecuteAsync(reportPath, workbook);
            var html = File.ReadAllText(reportPath);
            using (var all = ParsePayload(html))
            {
                Assert.That(SheetNames(all), Is.EqualTo(["集計", "入力 & 内部", "空シート"]));
                Assert.That(html, Does.Contain("PRIVATE-VALUE"));
                Assert.That(html, Does.Not.Contain("old report"));
            }

            await Assert.ThatAsync(() => export.ExecuteAsync(sourcePath, workbook), Throws.TypeOf<NotSupportedException>());
            Assert.That(File.ReadAllText(reportPath), Is.EqualTo(html));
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

        InteractiveWorkbookReport.Render(stream, workbook);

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
