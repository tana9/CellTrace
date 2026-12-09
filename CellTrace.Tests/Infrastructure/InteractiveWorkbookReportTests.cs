using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using CellTrace.Application.Workbooks;
using CellTrace.Domain.Workbooks;
using CellTrace.Infrastructure.Excel;
using CellTrace.Infrastructure.Reports;
using Xunit;

namespace CellTrace.Tests.Infrastructure;

public sealed class InteractiveWorkbookReportTests
{
    [Fact]
    public async Task EmbedsOnlySelectedSheetDataAndAllowsOnlyTrustedOfflineViewerAssets()
    {
        const string text = "</script><img src=https://example.invalid/pixel onerror=alert(1)> 値 & \"";
        var workbook = new WorkbookSnapshot(@"C:\private-location\サンプル.xlsx",
        [
            new("公開", [
                new("A1", null, text, CellValueType.Text, CellValueState.Input, "", 0,
                    Annotations: [new(AnnotationKind.Note, "AUTHOR-NOT-EXPORTED", "NOTE-NOT-EXPORTED")]),
                new("A2", "='内部'!A1", "42", CellValueType.Number, CellValueState.Cached, "", 0,
                    Analysis: new([new("内部", "A1", 1, 1, 1, 1)], []))
            ], ["B1:C2"], ReviewFindings: [new("A2", FormulaReviewKind.FormulaMismatch, "OLD-REVIEW", "0", "0")]),
            new("内部", [new("A1", null, "HIDDEN-SHEET-VALUE", CellValueType.Text, CellValueState.Input, "", 0)], [], IsHidden: true)
        ], [new("UnrelatedName", null, "SECRET-NAMED-VALUE")]);

        var directory = Directory.CreateTempSubdirectory("CellTrace-interactive-");
        var path = Path.Combine(directory.FullName, "viewer.html");
        try
        {
            var report = new ExportWorkbookReport(new HtmlWorkbookReportWriter(), new ReviewWorkbook(new LocalFormulaReview()));
            await report.ExecuteAsync(path, workbook, new(Format: WorkbookReportFormat.Interactive));
            var html = File.ReadAllText(path);
            Assert.DoesNotContain(text, html);
            Assert.DoesNotContain("<img src=", html);
            Assert.DoesNotContain("HIDDEN-SHEET-VALUE", html);
            Assert.DoesNotContain("SECRET-NAMED-VALUE", html);
            Assert.DoesNotContain("NOTE-NOT-EXPORTED", html);
            Assert.DoesNotContain("AUTHOR-NOT-EXPORTED", html);
            Assert.DoesNotContain("OLD-REVIEW", html);
            Assert.DoesNotContain("private-location", html);
            Assert.DoesNotContain("celltrace:workbook-drop", html);
            Assert.DoesNotContain("beginWorkbookTransfer", html);
            Assert.DoesNotContain("<script src=", html);
            Assert.DoesNotContain("<link rel=\"stylesheet\"", html);
            // Non-ASCII text is embedded as is, while the data still cannot close its element.
            Assert.Contains("\"name\":\"公開\"", html);
            Assert.Contains("\\u003C/script\\u003E", html);
            var csp = Regex.Match(html, """http-equiv="Content-Security-Policy" content="([^"]+)">""").Groups[1].Value;
            Assert.Contains("default-src 'none'", csp);
            Assert.Contains("form-action 'none'", csp);
            // The stylesheet's icons are data: images (masks); nothing else may load.
            Assert.Contains("img-src data:;", csp);
            Assert.DoesNotContain("'unsafe-inline'", csp);
            var assets = Regex.Matches(html, @"<(script|style)>([\s\S]*?)</\1>");
            Assert.True(assets.Count >= 3);
            foreach (Match asset in assets)
            {
                var hash = Convert.ToBase64String(SHA256.HashData(Encoding.UTF8.GetBytes(asset.Groups[2].Value)));
                Assert.Contains($"'sha256-{hash}'", csp);
            }

            using (var payload = ParsePayload(html))
            {
                var reportBook = payload.RootElement.GetProperty("workbook");
                Assert.Equal("サンプル.xlsx", reportBook.GetProperty("fileName").GetString());
                Assert.False(payload.RootElement.GetProperty("includeReview").GetBoolean());
                var sheet = Assert.Single(reportBook.GetProperty("sheets").EnumerateArray());
                Assert.Equal("公開", sheet.GetProperty("name").GetString());
                Assert.Equal("B1:C2", sheet.GetProperty("mergedRanges")[0].GetString());
                Assert.Equal(text, sheet.GetProperty("cells")[0].GetProperty("value").GetString());
                Assert.Equal("42", sheet.GetProperty("cells")[1].GetProperty("value").GetString());
                Assert.False(sheet.GetProperty("cells")[0].TryGetProperty("annotations", out _));
            }

            var sample = new ClosedXmlWorkbookReader().Read(Path.Combine(AppContext.BaseDirectory, "samples", "SalesSample.xlsx"));
            await report.ExecuteAsync(path, sample, new(WorkbookReportScope.SelectedSheets, true, ["売上明細"], WorkbookReportFormat.Interactive));
            using var reviewed = ParsePayload(File.ReadAllText(path));
            Assert.True(reviewed.RootElement.GetProperty("includeReview").GetBoolean());
            var reviewedSheet = Assert.Single(reviewed.RootElement.GetProperty("workbook").GetProperty("sheets").EnumerateArray());
            Assert.Contains(reviewedSheet.GetProperty("reviewFindings").EnumerateArray(),
                result => result.GetProperty("address").GetString() == "I5");
            Assert.DoesNotContain(Directory.EnumerateFiles(directory.FullName), candidate => candidate.EndsWith(".tmp", StringComparison.Ordinal));
        }
        finally
        {
            File.Delete(path);
            directory.Delete();
        }
    }

    private static JsonDocument ParsePayload(string html) => JsonDocument.Parse(Regex.Match(html,
        """<script type="application/json" id="celltrace-report-data">([\s\S]*?)</script>""").Groups[1].Value);
}
