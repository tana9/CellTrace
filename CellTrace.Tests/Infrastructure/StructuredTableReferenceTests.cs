using CellTrace.Domain.Workbooks;
using CellTrace.Infrastructure.Excel;
using Xunit;

namespace CellTrace.Tests.Infrastructure;

public sealed class StructuredTableReferenceTests
{
    [Fact]
    public void ResolvesWorkbookTableDataColumnsAndConservativeSum()
    {
        var table = new TableSnapshot("Sales", [new("Units", "C4:C7"), new("Price", "D4:D7"), new("Amount", "E4:E7")],
            3, 8, 3, HasHeader: true, HasTotals: true);
        var analyzer = new FormulaReferenceAnalyzer(["集計", "明細"], [], [("明細", table)]);

        var simple = analyzer.Analyze("=SUM(Sales[Amount])", "集計");
        Assert.Empty(simple.Warnings);
        Assert.True(simple.HasStaticSumRanges);
        Assert.Equal(new FormulaReference("明細", "E4:E7", 4, 7, 5, 5, "Sales[Amount]"), Assert.Single(simple.Refs));
        // The column stays as written in the preview and links to the top of its data rows.
        var link = Assert.Single(simple.Operands!);
        Assert.Equal(("Sales[Amount]", "明細", "E4", "E4:E7", true),
            ("=SUM(Sales[Amount])".Substring(link.Start, link.Length), link.Sheet, link.Address, link.Range, link.LinkOnly));

        var mixed = analyzer.Analyze("=SUM(sales[[#Data],[amount]],'明細'!E9)", "集計");
        Assert.True(mixed.HasStaticSumRanges);
        Assert.Empty(mixed.Warnings);
        Assert.Equal(2, mixed.Refs.Length);
        Assert.Equal("E4:E7", mixed.Refs[0].Addr);
        Assert.Equal("sales[[#Data],[amount]]", mixed.Refs[0].Alias);
        Assert.Equal("E9", mixed.Refs[1].Addr);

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
            Assert.Empty(result.Warnings);
            Assert.Equal(range, Assert.Single(result.Refs).Addr);
            Assert.False(result.HasStaticSumRanges);
        }

        var noTotals = new FormulaReferenceAnalyzer(["明細"], [], [("明細", table with { LastRow = 7, HasTotals = false })]);
        var absentTotal = noTotals.Analyze("=Sales[[#Totals],[Amount]]", "明細");
        Assert.Empty(absentTotal.Refs);
        Assert.Contains("集計行なし: Sales", absentTotal.Warnings);
        Assert.Equal("E3:E7", Assert.Single(noTotals.Analyze("=Sales[[#All],[Amount]]", "明細").Refs).Addr);

        var noHeader = new FormulaReferenceAnalyzer(["明細"], [], [("明細", table with { FirstRow = 4, HasHeader = false })]);
        Assert.Contains("見出し行なし: Sales", noHeader.Analyze("=Sales[[#Headers],[Amount]]", "明細").Warnings);

        var currentRow = analyzer.Analyze("=[@Units]*[@[Price]]", "明細", "E5");
        Assert.Empty(currentRow.Warnings);
        Assert.Equal(["C5", "D5"], currentRow.Refs.Select(r => r.Addr!).ToArray());
        Assert.Equal(["C5", "D5"], currentRow.Operands!.Select(r => r.Address!).ToArray());
        Assert.False(analyzer.Analyze("=SUM([@Units])", "明細", "E5").HasStaticSumRanges);
        Assert.Equal("D7", Assert.Single(analyzer.Analyze("=Sales[[#This Row],[Price]]", "明細", "G7").Refs).Addr);
        foreach (var (formula, sheet, address) in new[]
        {
            ("=[@Units]", "明細", "G5"), ("=[@Units]", "明細", "E3"), ("=[@Units]", "明細", "E8"),
            ("=Sales[@Amount]", "集計", "G5"), ("=Sales[@Amount]", "明細", "G9")
        })
        {
            var invalid = analyzer.Analyze(formula, sheet, address);
            Assert.Empty(invalid.Refs);
            Assert.NotEmpty(invalid.Warnings);
        }

        foreach (var expression in new[]
        {
            "=SUM(Sales[@Amount])", "=SUM([Amount])", "=SUM(Sales[Missing])", "=SUM(Unknown[Amount])"
        })
        {
            var result = analyzer.Analyze(expression, "明細");
            Assert.False(result.HasStaticSumRanges);
            Assert.Empty(result.Refs);
            Assert.NotEmpty(result.Warnings);
        }
    }
}
