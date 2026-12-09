using System.IO;
using System.Security.Cryptography;
using System.Text.RegularExpressions;
using CellTrace.Application.Workbooks;
using CellTrace.Infrastructure.Excel;
using CellTrace.Infrastructure.Reports;
using ClosedXML.Excel;
using Xunit;

namespace CellTrace.Tests.Infrastructure;

public sealed class HtmlWorkbookReportTests
{
    [Fact]
    public void LinksResolvedIndirectRangesOnlyWhenTheAddressInputsAreAvailable()
    {
        using var fixture = new XLWorkbook();
        var summary = fixture.AddWorksheet("集計");
        var inputs = fixture.AddWorksheet("Input's data");
        inputs.Cell("A1").Value = "Z";
        summary.Cell("A1").FormulaA1 = "COUNTIF(INDIRECT(\"$B$4:$B$2\"),\">0\")";
        summary.Cell("A2").FormulaA1 = "INDIRECT('Input''s data'!A1&\"9\")";
        summary.Cell("A3").FormulaA1 = "INDIRECT(A4&\"X7\")";
        summary.Cell("A4").FormulaA1 = "1+1";
        var snapshot = new ClosedXmlWorkbookReader().Read(() =>
        {
            var stream = new MemoryStream();
            fixture.SaveAs(stream);
            stream.Position = 0;
            return stream;
        }, "sample.xlsx");

        using var full = new StringWriter();
        new HtmlWorkbookReport(full, snapshot).Render();
        Assert.Contains("href=\"#cell-0-B2\"", full.ToString());
        Assert.Contains("集計!B2:B4", full.ToString());
        Assert.Contains("href=\"#cell-0-Z9\"", full.ToString());
        Assert.DoesNotContain("href=\"#cell-0-X7\"", full.ToString());

        using var filtered = new StringWriter();
        new HtmlWorkbookReport(filtered, snapshot with { Sheets = [snapshot.Sheets[0]] }).Render();
        Assert.Contains("出力対象外", filtered.ToString());
        Assert.DoesNotContain("href=\"#cell-0-Z9\"", filtered.ToString());
    }

    [Fact]
    public async Task WritesEverySheetWithNavigableReferencesAndNoExecutableWorkbookContent()
    {
        var dir = Directory.CreateTempSubdirectory("CellTrace-report-");
        var source = Path.Combine(dir.FullName, "受注 & 集計.xlsx");
        var report = Path.Combine(dir.FullName, "report.html");
        try
        {
            using (var fixture = new XLWorkbook())
            {
                var summary = fixture.AddWorksheet("集計");
                var hidden = fixture.AddWorksheet("入力 & 内部");
                fixture.AddWorksheet("空シート");
                hidden.Visibility = XLWorksheetVisibility.VeryHidden;
                hidden.Cell("A2").Value = "<script>workbook input</script>";
                hidden.Cell("A3").CreateComment().AddText("NOT-IN-REPORT");
                hidden.Cell("A10").Value = 987;
                hidden.Row(10).Hide();
                summary.Cell("A1").FormulaA1 = "'入力 & 内部'!A2";
                summary.Cell("B1").FormulaA1 = "SUM('入力 & 内部'!$A:$A)";
                summary.Cell("C1").FormulaA1 = "INDIRECT(\"A2\")";
                summary.Cell("D1").FormulaA1 = "'入力 & 内部'!Z50";
                fixture.SaveAs(source);
            }

            var original = SHA256.HashData(File.ReadAllBytes(source));
            var workbook = new ClosedXmlWorkbookReader().Read(source);
            Assert.True(workbook.Sheets[1].IsHidden);
            Assert.Equal("NOT-IN-REPORT", workbook.Sheets[1].Cells.Single(c => c.Address == "A3").Annotations!.Single().Text);
            File.WriteAllText(report, "Previous report");
            var export = new ExportWorkbookReport(new HtmlWorkbookReportWriter(), new ReviewWorkbook(new LocalFormulaReview()));
            await export.ExecuteAsync(report, workbook, new(WorkbookReportScope.AllSheets));
            var html = File.ReadAllText(report);
            Assert.Contains("受注 &amp; 集計.xlsx", html);
            Assert.Contains("入力 &amp; 内部", html);
            Assert.Contains("空シート", html);
            Assert.Contains("非表示", html);
            Assert.Contains("987", html);
            Assert.Contains("保存値なし", html);
            Assert.Contains("動的に決まる参照", html);
            Assert.Contains("&lt;script&gt;workbook input&lt;/script&gt;", html);
            Assert.DoesNotContain("<script", html);
            Assert.DoesNotContain("NOT-IN-REPORT", html);
            Assert.DoesNotContain(dir.FullName, html);
            Assert.DoesNotContain("Previous report", html);
            Assert.Contains("href=\"#cell-1-A2\"", html);
            Assert.Contains("href=\"#cell-1-A1\"", html);
            Assert.Contains("href=\"#cell-1-Z50\"", html);
            Assert.DoesNotContain("id=\"cell-1-A3\"", html);
            Assert.True(html.IndexOf("id=\"cell-1-A2\"", StringComparison.Ordinal)
                < html.IndexOf("id=\"cell-1-A10\"", StringComparison.Ordinal));
            var ids = Regex.Matches(html, " id=\"([^\"]+)\"").Select(m => m.Groups[1].Value).ToArray();
            Assert.Equal(ids.Length, ids.Distinct().Count());
            foreach (Match link in Regex.Matches(html, " href=\"#([^\"]+)\""))
                Assert.Contains(link.Groups[1].Value, ids);
            Assert.Equal(original, SHA256.HashData(File.ReadAllBytes(source)));
            Assert.Empty(Directory.EnumerateFiles(dir.FullName, "*.tmp"));
            await export.ExecuteAsync(report, workbook);
            var visible = File.ReadAllText(report);
            Assert.Contains("空シート", visible);
            Assert.Contains("出力対象外", visible);
            Assert.DoesNotContain("workbook input", visible);
            Assert.DoesNotContain("987", visible);
            Assert.DoesNotContain("href=\"#cell-1-A2\"", visible);
            // Formula text remains verbatim; selected sheets and cached results are not a redaction feature.
            Assert.Contains("!A2", visible);

            await export.ExecuteAsync(report, workbook, new(WorkbookReportScope.SelectedSheets, SheetNames: ["入力 & 内部"]));
            var selected = File.ReadAllText(report);
            Assert.Contains("&lt;script&gt;workbook input&lt;/script&gt;", selected);
            Assert.DoesNotContain("空シート", selected);
            Assert.DoesNotContain("id=\"sheet-1\"", selected);
            await Assert.ThrowsAsync<ArgumentException>(() =>
                export.ExecuteAsync(report, workbook, new(WorkbookReportScope.SelectedSheets, SheetNames: [])));
            await Assert.ThrowsAsync<ArgumentException>(() =>
                export.ExecuteAsync(report, workbook, new(WorkbookReportScope.SelectedSheets, SheetNames: ["集計", "不存在"])));
            Assert.Equal(selected, File.ReadAllText(report));

            var sample = new ClosedXmlWorkbookReader().Read(Path.Combine(AppContext.BaseDirectory, "samples", "SalesSample.xlsx"));
            Assert.All(sample.Sheets, sheet => Assert.Null(sheet.ReviewFindings));
            await export.ExecuteAsync(report, sample);
            Assert.DoesNotContain("=G5*H5", File.ReadAllText(report));
            await export.ExecuteAsync(report, sample, new WorkbookReportOptions(IncludeReview: true));
            Assert.Contains("=G5*H5", File.ReadAllText(report));
            Assert.All(sample.Sheets, sheet => Assert.Null(sheet.ReviewFindings));
            await Assert.ThrowsAsync<NotSupportedException>(() =>
                new ExportWorkbookReport(new HtmlWorkbookReportWriter(), new ReviewWorkbook(new LocalFormulaReview())).ExecuteAsync(source, workbook));
            Assert.Equal(original, SHA256.HashData(File.ReadAllBytes(source)));
        }
        finally
        {
            File.Delete(source);
            File.Delete(report);
            dir.Delete();
        }
    }
}
