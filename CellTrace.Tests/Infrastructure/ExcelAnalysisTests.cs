using System.Globalization;
using CellTrace.Domain.Workbooks;
using CellTrace.Infrastructure.Excel;
using ClosedXML.Excel;
using Xunit;

namespace CellTrace.Tests.Infrastructure;

public sealed class ExcelAnalysisTests
{
    private readonly FormulaReferenceAnalyzer analyzer = new(
        ["Summary", "Input Data", "O'Brien", "Last"],
        [
            new NameSnapshot("Amount", null, "'Input Data'!$A$2:$A$5"),
            new NameSnapshot("Amount", "Summary", "'O''Brien'!$C$5"),
            new NameSnapshot("Rate", null, "=0.1"),
            new NameSnapshot("Moving", null, "OFFSET('Input Data'!A1,0,0)")
        ]);

    [Fact]
    public void ResolvesQuotedSheetsRangesAndNames()
    {
        var result = analyzer.Analyze("=SUM(Amount,'Input Data'!$A1:B$2,A:A,2:3,Rate,A1,A1)", "Summary");
        Assert.Empty(result.Warnings);
        Assert.Collection(result.Refs,
            r => Assert.Equal(("O'Brien", "C5", "Amount"), (r.Sheet, r.Addr, r.Alias)),
            r => Assert.Equal(("Input Data", "A1:B2", 1, 2, 1, 2), (r.Sheet, r.Addr, r.R1, r.R2, r.C1, r.C2)),
            r => Assert.Equal(("A:A", 1, 1048576), (r.Addr, r.R1, r.R2)),
            r => Assert.Equal(("2:3", 1, 16384), (r.Addr, r.C1, r.C2)),
            r => Assert.Equal(("Rate", "0.1"), (r.Alias, r.Literal)),
            r => Assert.Equal(("Summary", "A1"), (r.Sheet, r.Addr)));
        Assert.Equal("A2:A5", Assert.Single(analyzer.Analyze("=Amount", "Last").Refs).Addr);
    }

    [Fact]
    public void WarnsWithoutGuessingAndKeepsIndependentReferences()
    {
        var dynamicResult = analyzer.Analyze("=IF(A1>0,INDIRECT(\"D4\"),B2)+Moving", "Summary");
        Assert.Equal(new[] { "A1", "B2" }, dynamicResult.Refs.Select(r => r.Addr));
        Assert.Equal(3, dynamicResult.Warnings.Length);
        Assert.Equal(2, dynamicResult.UnresolvedReferences!.Length);
        Assert.Contains(dynamicResult.UnresolvedReferences, warning => warning.Contains("INDIRECT"));
        var conditional = analyzer.Analyze("=IF(A1>0,B1,C1)", "Summary");
        Assert.Single(conditional.Warnings);
        Assert.Null(conditional.UnresolvedReferences);
        var special = analyzer.Analyze("=SUM('Input Data:Last'!A1,B3)", "Summary");
        Assert.Equal("B3", Assert.Single(special.Refs).Addr);
        Assert.Single(special.Warnings);
        var external = analyzer.Analyze("=SUM([1]Data!A1,B3)", "Summary");
        Assert.Equal("B3", Assert.Single(external.Refs).Addr);
        Assert.Single(external.Warnings);
        Assert.Contains("外部ブック", Assert.Single(external.UnresolvedReferences!));
        var table = analyzer.Analyze("=SUM(Table1[Amount],C4)", "Summary");
        Assert.Equal("C4", Assert.Single(table.Refs).Addr);
        Assert.Single(table.Warnings);
        Assert.Empty(analyzer.Analyze("=SUM(B1", "Summary").Refs);
        Assert.NotEmpty(analyzer.Analyze("=SUM(B1", "Summary").Warnings);
        Assert.Empty(analyzer.Analyze("=\"A1:B2\"", "Summary").Refs);
    }

    [Fact]
    public void KeepsExactSpansForEachSubstitutableOperand()
    {
        const string formula = " =ROUND( 'O''Brien'!$C$5 + A1*A1 + Rate, 1)+SUM(A1:C4)+INDIRECT(A2)+ROW(B1) ";
        var result = analyzer.Analyze(formula, "Summary");
        Assert.NotNull(result.Operands);
        Assert.Equal(new[] { "'O''Brien'!$C$5", "A1", "A1", "Rate" },
            result.Operands!.Where(o => !o.LinkOnly && o.Indirect is null).Select(o => formula.Substring(o.Start, o.Length)));
        Assert.Equal(("O'Brien", "C5"), (result.Operands![0].Sheet, result.Operands[0].Address));
        Assert.Equal("0.1", result.Operands.Last(o => !o.LinkOnly && o.Indirect is null).Literal);
        Assert.Null(analyzer.Analyze("=SUM(A:A)", "Summary").Operands);
        Assert.Single(analyzer.Analyze("=INDIRECT(A2)", "Summary").Operands!, o => o.Indirect is not null);
    }

    [Theory]
    // Compared, joined or chosen by IF: a text or TRUE/FALSE value can be shown in place of the cell.
    [InlineData("=IF(B1=\"済\",B2,B3)", "B1,B2,B3")]
    [InlineData("=B1&\"様\"", "B1")]
    [InlineData("=IFERROR(B1,\"-\")", "B1")]
    [InlineData("=B1", "B1")]
    [InlineData("=IF(AND(B1>0,B2<>\"\"),1,0)", "B1,B2")]
    // Arithmetic and SUM: only numbers, because text would change what the formula means.
    [InlineData("=B1+B2", "")]
    [InlineData("=IF(B1>0,SUM(B2,B3),B4*2)", "B1")]
    public void MarksOperandsWhereTextValuesCanBeShown(string formula, string textOperands)
    {
        var result = analyzer.Analyze(formula, "Summary");
        var marked = result.Operands!.Where(o => o.AcceptsText).Select(o => o.Address);
        Assert.Equal(textOperands, string.Join(",", marked));
    }

    [Theory]
    // A range is one link to its top-left cell and carries its bounds.
    [InlineData("=SUM(A1:$C$4)", "A1:$C$4|A1|A1:C4")]
    [InlineData("=SUM('O''Brien'!c4:a1)+B2", "'O''Brien'!c4:a1|A1|A1:C4")]
    // Where no value is shown (VLOOKUP, ROW, OFFSET), cells and ranges are still linked.
    [InlineData("=VLOOKUP(B1,A1:B4,2,0)", "B1|B1|,A1:B4|A1|A1:B4")]
    [InlineData("=ROW(C3)+OFFSET(D4,1,0)", "C3|C3|,D4|D4|")]
    // Whole rows and columns have no cell to go to.
    [InlineData("=SUM(A:A)", "")]
    [InlineData("=SUM(3:5)", "")]
    public void LinksReferencesThatAreKeptAsWritten(string formula, string expected)
    {
        var result = analyzer.Analyze(formula, "Summary");
        var links = (result.Operands ?? []).Where(o => o.LinkOnly)
            .Select(o => formula.Substring(o.Start, o.Length) + "|" + o.Address + "|" + o.Range);
        Assert.Equal(expected, string.Join(",", links));
    }

    [Theory]
    [InlineData("=LOG10(A1)*LN(A2)", "A1,A2", "")]
    [InlineData("=CEILING.MATH(A1,10)+_xlfn.CEILING.MATH(A2)+_xlfn._xlws.FLOOR.MATH(A3)", "A1,A2,A3", "")]
    [InlineData("=EOMONTH(DATE(A1,A2,1),0)", "A1,A2", "")]
    // Text functions read their arguments as text, so a text value may be shown there.
    [InlineData("=LEFT(A1,A2)&UPPER(A3)", "A1,A2,A3", "A1,A2,A3")]
    // Functions that use the reference itself or want a range: left as written.
    [InlineData("=ROW(A1)+COUNTIF(A2,\">0\")+VLOOKUP(A3,B1:C9,2,0)", "", "")]
    public void ShowsValuesInsideFunctionsThatOnlyUseValues(string formula, string substituted, string textAllowed)
    {
        var operands = (analyzer.Analyze(formula, "Summary").Operands ?? [])
            .Where(o => !o.LinkOnly && o.Indirect is null && o.Address is not null).ToArray();
        Assert.Equal(substituted, string.Join(",", operands.Select(o => o.Address)));
        Assert.Equal(textAllowed, string.Join(",", operands.Where(o => o.AcceptsText).Select(o => o.Address)));
    }

    [Fact]
    public void LinksDefinedNamesToTheRangeTheyNameAndShowsConstantsAsValues()
    {
        // Outside Summary, Amount is the workbook-level 'Input Data'!$A$2:$A$5.
        const string formula = "=SUM(Amount)*Rate+COUNTIF(Moving,1)";
        var result = analyzer.Analyze(formula, "Last");
        var amount = Assert.Single(result.Operands!, o => o.LinkOnly);
        Assert.Equal(("Amount", "Input Data", "A2", "A2:A5"),
            (formula.Substring(amount.Start, amount.Length), amount.Sheet, amount.Address, amount.Range));
        Assert.Equal("0.1", Assert.Single(result.Operands!, o => o.Literal is not null).Literal);
    }

    [Fact]
    public void ReadsFunctionNamesThatLookLikeCellAddresses()
    {
        // LOG10, ATAN2 and DAYS360 are also valid addresses; the parser hands them over as "a cell called".
        var result = analyzer.Analyze("=LOG10(A1)+ATAN2(A1,A2)+DAYS360(A1,A2)", "Summary");
        Assert.Empty(result.Warnings);
        Assert.Equal(["A1", "A2"], result.Refs.Select(r => r.Addr));
    }

    [Theory]
    // Text, numbers and single cells joined with &: the viewer rebuilds the address from saved values.
    [InlineData("=INDIRECT(\"B3\")", "INDIRECT(\"B3\")", "B3")]
    [InlineData("=INDIRECT(\"'\"&'Input Data'!b7&\"'!E5\")*2", "INDIRECT(\"'\"&'Input Data'!b7&\"'!E5\")", "'|Input Data!B7|'!E5")]
    [InlineData("=SUM(INDIRECT(\"A\"&2,TRUE))", "INDIRECT(\"A\"&2,TRUE)", "A|2")]
    // R1C1 style, other functions in the address, or a range as a piece: left as written.
    [InlineData("=INDIRECT(\"R1C1\",FALSE)", null, null)]
    [InlineData("=INDIRECT(\"A\"&ROW())", null, null)]
    [InlineData("=INDIRECT(A1:A2)", null, null)]
    public void ReadsTheAddressPiecesOfIndirect(string formula, string? call, string? pieces)
    {
        var result = analyzer.Analyze(formula, "Summary");
        var indirect = result.Operands?.SingleOrDefault(o => o.Indirect is not null);
        Assert.Equal(call, indirect is null ? null : formula.Substring(indirect.Start, indirect.Length));
        Assert.Equal(pieces, indirect is null
            ? null
            : string.Join("|", indirect.Indirect!.Select(p => p.Text ?? $"{p.Sheet}!{p.Address}")));
        Assert.Contains(result.Warnings, w => w.StartsWith("INDIRECT", StringComparison.Ordinal));
    }

    [Theory]
    [InlineData("=COUNTIF(INDIRECT(\"B3:B8\"),\">0\")")]
    [InlineData("=VLOOKUP(A1,INDIRECT(\"B3:B8\"),1,FALSE)")]
    public void CollectsIndirectInsideReferenceTakingFunctionsWithoutReplacingTheCall(string formula)
    {
        var operand = Assert.Single(analyzer.Analyze(formula, "Summary").Operands!, o => o.Indirect is not null);
        Assert.True(operand.LinkOnly);
        Assert.Equal("B3:B8", Assert.Single(operand.Indirect!).Text);
        Assert.Equal("INDIRECT(\"B3:B8\")", formula.Substring(operand.Start, operand.Length));
    }

    [Fact]
    public void OmitsTheTextFlagFromJsonWhenItIsFalse()
    {
        var options = new System.Text.Json.JsonSerializerOptions(System.Text.Json.JsonSerializerDefaults.Web);
        Assert.DoesNotContain("acceptsText", System.Text.Json.JsonSerializer.Serialize(new FormulaOperand(0, 2, "S", "A1", null), options));
        Assert.Contains("\"acceptsText\":true", System.Text.Json.JsonSerializer.Serialize(new FormulaOperand(0, 2, "S", "A1", null, true), options));
    }

    [Fact]
    public void FormatsExcelValuesWithoutChangingTheRawValue()
    {
        var format = new ExcelCellFormatter(CultureInfo.GetCultureInfo("ja-JP"), false);
        Assert.Equal("1,234.50", format.Format(1234.5, "", 4));
        Assert.Equal("12.5%", format.Format(0.125, "0.0%", 0));
        Assert.Equal("¥1,250", format.Format(1250, "\"¥\"#,##0", 0));
        Assert.Equal("(1,250)", format.Format(-1250, "#,##0;(#,##0)", 0));
        Assert.Equal("2026年12月09日", format.Format(new DateTime(2026, 12, 9), "yyyy\"年\"mm\"月\"dd\"日\"", 0));
        Assert.Equal("2026/12/9", format.Format(new DateTime(2026, 12, 9), "", 14));
        Assert.Equal("0012", format.Format(12, "0000", 0));
        Assert.Equal("36:00:00", format.Format(TimeSpan.FromHours(36), "[h]:mm:ss", 0));
        Assert.Null(format.Format(default, "0000", 0));
        Assert.Equal("1904-01-01", new ExcelCellFormatter(CultureInfo.GetCultureInfo("ja-JP"), true).Format(0, "yyyy-mm-dd", 0));
    }
}
