using CellTrace.Domain.Workbooks;
using CellTrace.Infrastructure.Excel;
using NUnit.Framework;

namespace CellTrace.Tests.Infrastructure;

public sealed class StructuredTableReferenceTests
{
    [Test]
    public void ResolvesWorkbookTableDataColumnsAndConservativeSum()
    {
        var table = new TableSnapshot("Sales", [new("Units", "C4:C7"), new("Price", "D4:D7"), new("Amount", "E4:E7")],
            3, 8, 3, HasHeader: true, HasTotals: true);
        var analyzer = new FormulaReferenceAnalyzer(["集計", "明細"], [], [("明細", table)]);

        var simple = analyzer.Analyze("=SUM(Sales[Amount])", "集計");
        Assert.That(simple.Warnings, Is.Empty);
        Assert.That(simple.HasStaticSumRanges, Is.True);
        Assert.That(Enumerable.Single(simple.Refs), Is.EqualTo(new FormulaReference("明細", "E4:E7", 4, 7, 5, 5, "Sales[Amount]")));
        // The column stays as written in the preview and links to the top of its data rows.
        var link = Enumerable.Single(simple.Operands!);
        Assert.That(("=SUM(Sales[Amount])".Substring(link.Start, link.Length), link.Sheet, link.Address, link.Range, link.LinkOnly), Is.EqualTo(("Sales[Amount]", "明細", "E4", "E4:E7", true)));

        var mixed = analyzer.Analyze("=SUM(sales[[#Data],[amount]],'明細'!E9)", "集計");
        Assert.That(mixed.HasStaticSumRanges, Is.True);
        Assert.That(mixed.Warnings, Is.Empty);
        Assert.That(mixed.Refs.Length, Is.EqualTo(2));
        Assert.That(mixed.Refs[0].Addr, Is.EqualTo("E4:E7"));
        Assert.That(mixed.Refs[0].Alias, Is.EqualTo("sales[[#Data],[amount]]"));
        Assert.That(mixed.Refs[1].Addr, Is.EqualTo("E9"));

        foreach (var (formula, range) in new[]
        {
            ("=SUM(Sales[[#Totals],[Amount]])", "E8"),
            ("=Sales[[#Headers],[Amount]]", "E3"),
            ("=Sales[[#All],[Amount]]", "E3:E8"),
            ("=SUM(Sales[#Totals])", "C8:E8"),
            ("=COUNT(Sales[#All])", "C3:E8"),
            ("=SUM(Sales[[#All],[Units]:[Amount]])", "C3:E8")
        })
        {
            var result = analyzer.Analyze(formula, "集計");
            Assert.That(result.Warnings, Is.Empty);
            Assert.That(Enumerable.Single(result.Refs).Addr, Is.EqualTo(range));
            Assert.That(result.HasStaticSumRanges, Is.False);
        }

        var noTotals = new FormulaReferenceAnalyzer(["明細"], [], [("明細", table with { LastRow = 7, HasTotals = false })]);
        var absentTotal = noTotals.Analyze("=Sales[[#Totals],[Amount]]", "明細");
        Assert.That(absentTotal.Refs, Is.Empty);
        Assert.That(absentTotal.Warnings, Does.Contain("集計行なし: Sales"));
        Assert.That(Enumerable.Single(noTotals.Analyze("=Sales[[#All],[Amount]]", "明細").Refs).Addr, Is.EqualTo("E3:E7"));

        var noHeader = new FormulaReferenceAnalyzer(["明細"], [], [("明細", table with { FirstRow = 4, HasHeader = false })]);
        Assert.That(noHeader.Analyze("=Sales[[#Headers],[Amount]]", "明細").Warnings, Does.Contain("見出し行なし: Sales"));

        var currentRow = analyzer.Analyze("=[@Units]*[@[Price]]", "明細", "E5");
        Assert.That(currentRow.Warnings, Is.Empty);
        Assert.That(currentRow.Refs.Select(r => r.Addr!).ToArray(), Is.EqualTo(new[] { "C5", "D5" }));
        Assert.That(currentRow.Operands!.Select(r => r.Address!).ToArray(), Is.EqualTo(new[] { "C5", "D5" }));
        Assert.That(analyzer.Analyze("=SUM([@Units])", "明細", "E5").HasStaticSumRanges, Is.False);
        Assert.That(Enumerable.Single(analyzer.Analyze("=Sales[[#This Row],[Price]]", "明細", "G7").Refs).Addr, Is.EqualTo("D7"));
        foreach (var (formula, sheet, address) in new[]
        {
            ("=[@Units]", "明細", "G5"), ("=[@Units]", "明細", "E3"), ("=[@Units]", "明細", "E8"),
            ("=Sales[@Amount]", "集計", "G5"), ("=Sales[@Amount]", "明細", "G9")
        })
        {
            var invalid = analyzer.Analyze(formula, sheet, address);
            Assert.That(invalid.Refs, Is.Empty);
            Assert.That(invalid.Warnings, Is.Not.Empty);
        }

        foreach (var expression in new[]
        {
            "=SUM(Sales[@Amount])", "=SUM([Amount])", "=SUM(Sales[Missing])", "=SUM(Unknown[Amount])"
        })
        {
            var result = analyzer.Analyze(expression, "明細");
            Assert.That(result.HasStaticSumRanges, Is.False);
            Assert.That(result.Refs, Is.Empty);
            Assert.That(result.Warnings, Is.Not.Empty);
        }
    }
}
