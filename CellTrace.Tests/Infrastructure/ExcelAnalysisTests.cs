using System.Globalization;
using CellTrace.Domain.Workbooks;
using CellTrace.Infrastructure.Excel;
using ClosedXML.Excel;
using NUnit.Framework;

namespace CellTrace.Tests.Infrastructure;

public sealed class ExcelAnalysisTests
{
    private readonly FormulaReferenceAnalyzer _analyzer = new(
        ["Summary", "Input Data", "O'Brien", "Last"],
        [
            new NameSnapshot("Amount", null, "'Input Data'!$A$2:$A$5"),
            new NameSnapshot("Amount", "Summary", "'O''Brien'!$C$5"),
            new NameSnapshot("Rate", null, "=0.1"),
            new NameSnapshot("Moving", null, "OFFSET('Input Data'!A1,0,0)")
        ]);

    [Test]
    public void ResolvesQuotedSheetsRangesAndNames()
    {
        var result = _analyzer.Analyze("=SUM(Amount,'Input Data'!$A1:B$2,A:A,2:3,Rate,A1,A1)", "Summary");
        Assert.That(result.Warnings, Is.Empty);
        var refs = result.Refs;
        Assert.That(refs, Has.Length.EqualTo(6));
        Assert.That((refs[0].Sheet, refs[0].Addr, refs[0].Alias), Is.EqualTo(("O'Brien", "C5", "Amount")));
        Assert.That((refs[1].Sheet, refs[1].Addr, refs[1].R1, refs[1].R2, refs[1].C1, refs[1].C2), Is.EqualTo(("Input Data", "A1:B2", 1, 2, 1, 2)));
        Assert.That((refs[2].Addr, refs[2].R1, refs[2].R2), Is.EqualTo(("A:A", 1, 1048576)));
        Assert.That((refs[3].Addr, refs[3].C1, refs[3].C2), Is.EqualTo(("2:3", 1, 16384)));
        Assert.That((refs[4].Alias, refs[4].Literal), Is.EqualTo(("Rate", "0.1")));
        Assert.That((refs[5].Sheet, refs[5].Addr), Is.EqualTo(("Summary", "A1")));
        Assert.That(Enumerable.Single(_analyzer.Analyze("=Amount", "Last").Refs).Addr, Is.EqualTo("A2:A5"));
    }

    [Test]
    public void WarnsWithoutGuessingAndKeepsIndependentReferences()
    {
        var dynamicResult = _analyzer.Analyze("=IF(A1>0,INDIRECT(\"D4\"),B2)+Moving", "Summary");
        Assert.That(dynamicResult.Refs.Select(r => r.Addr), Is.EqualTo(["A1", "B2"]));
        Assert.That(dynamicResult.Warnings.Length, Is.EqualTo(3));
        Assert.That(dynamicResult.UnresolvedReferences!.Length, Is.EqualTo(2));
        Assert.That(dynamicResult.UnresolvedReferences!.Any(warning => warning.Contains("INDIRECT")), Is.True);
        var conditional = _analyzer.Analyze("=IF(A1>0,B1,C1)", "Summary");
        Assert.That(conditional.Warnings, Has.Exactly(1).Items);
        Assert.That(conditional.UnresolvedReferences, Is.Null);
        // A 3D reference reads the same cell on each sheet from the first to the last, in the workbook's order.
        var span = _analyzer.Analyze("=SUM('Input Data:Last'!A1,B3)", "Summary");
        Assert.That(span.Refs.Select(r => (r.Sheet, r.Addr, r.Alias)), Is.EqualTo(new[]
        {
            ("Input Data", "A1", "Input Data:Last"), ("O'Brien", "A1", "Input Data:Last"), ("Last", "A1", "Input Data:Last"),
            ("Summary", "B3", (string?)null)
        }));
        Assert.That(span.Warnings, Is.Empty);
        Assert.That(_analyzer.Analyze("=SUM(Last:'Input Data'!A1:A3)", "Summary").Refs.Select(r => r.Sheet),
            Is.EqualTo(["Input Data", "O'Brien", "Last"]), "a span written backwards covers the same sheets");
        Assert.That(_analyzer.Analyze("=SUM(Nowhere:Last!A1)", "Summary").Warnings, Is.EqualTo(["シート名を解決できません: Nowhere"]));
        var external = _analyzer.Analyze("=SUM([1]Data!A1,B3)", "Summary");
        Assert.That(Enumerable.Single(external.Refs).Addr, Is.EqualTo("B3"));
        Assert.That(external.Warnings, Has.Exactly(1).Items);
        Assert.That(Enumerable.Single(external.UnresolvedReferences!), Does.Contain("外部ブック"));
        Assert.That(Enumerable.Single(external.Externals!), Is.EqualTo(new ExternalCellReference("[1]", "Data", "A1", 1, 1, 1, 1, 1)));
        var table = _analyzer.Analyze("=SUM(Table1[Amount],C4)", "Summary");
        Assert.That(Enumerable.Single(table.Refs).Addr, Is.EqualTo("C4"));
        Assert.That(table.Warnings, Has.Exactly(1).Items);
        Assert.That(_analyzer.Analyze("=SUM(B1", "Summary").Refs, Is.Empty);
        Assert.That(_analyzer.Analyze("=SUM(B1", "Summary").Warnings, Is.Not.Empty);
        Assert.That(_analyzer.Analyze("=\"A1:B2\"", "Summary").Refs, Is.Empty);
    }

    [Test]
    public void SeparatesIfReferencesAcrossNestedBranchesWithoutLosingOverallReferences()
    {
        const string formula = "=IF(A1>0,B1,IF(C1,D1,B1))+B1";
        var result = _analyzer.Analyze(formula, "Summary");
        Assert.That(result.Ifs, Has.Length.EqualTo(2));
        var outer = result.Ifs![0];
        var inner = result.Ifs[1];
        Assert.That(formula.Substring(outer.Condition.Start, outer.Condition.Length), Is.EqualTo("A1>0"));
        Assert.That(outer.Condition.Refs.Select(r => r.Addr), Is.EqualTo(["A1"]));
        Assert.That(outer.WhenTrue.Refs.Select(r => r.Addr), Is.EqualTo(["B1"]));
        Assert.That(outer.WhenFalse.Refs.Select(r => r.Addr), Is.EqualTo(["C1", "D1", "B1"]));
        Assert.That(inner.Condition.Refs.Select(r => r.Addr), Is.EqualTo(["C1"]));
        Assert.That(inner.WhenTrue.Refs.Select(r => r.Addr), Is.EqualTo(["D1"]));
        Assert.That(inner.WhenFalse.Refs.Select(r => r.Addr), Is.EqualTo(["B1"]));
        Assert.That(outer.Test?.Op, Is.EqualTo(">"));
        Assert.That(outer.Test!.Values!.Select(v => v.Reference?.Addr ?? v.Literal), Is.EqualTo(["A1", "0"]));
        Assert.That(inner.Test?.Op, Is.EqualTo("VALUE"));
        Assert.That(inner.Test!.Values![0].Reference?.Addr, Is.EqualTo("C1"));
        Assert.That(result.Refs.Select(r => r.Addr), Is.EqualTo(["A1", "B1", "C1", "D1"]));
        Assert.That(result.RefsOutsideIfs?.Select(r => r.Addr), Is.EqualTo(["B1"]), "+B1 after the IF");
        Assert.That(outer.WhenFalse.OwnRefs, Is.Empty, "the false branch is the inner IF alone");
        Assert.That(outer.WhenTrue.OwnRefs, Is.Null, "the same as Refs");
        Assert.That(_analyzer.Analyze("=IF(A1>0,IF(C1,D1,0)+B1,0)", "Summary").Ifs![0].WhenTrue.OwnRefs?.Select(r => r.Addr),
            Is.EqualTo(["B1"]), "B1 is written in the branch, C1 and D1 in the IF inside it");
        Assert.That(_analyzer.Analyze("=IF(A1>0,B1,C1)", "Summary").RefsOutsideIfs, Is.Empty);
        Assert.That(_analyzer.Analyze("=A1+B1", "Summary").RefsOutsideIfs, Is.Null);
    }

    [Test]
    public void RecordsBranchValuesAndWhenAnIfsResultIsTheCellsValue()
    {
        var nested = _analyzer.Analyze("=IF(A1>0,B1,IF(C1,5,\"x\"))", "Summary").Ifs!;
        Assert.That(nested[0].Whole, Is.True);
        Assert.That(nested[0].Parent, Is.Null);
        Assert.That(nested[0].TrueValue?.Reference?.Addr, Is.EqualTo("B1"));
        Assert.That(nested[0].FalseValue, Is.Null, "an IF is not one value");
        Assert.That(nested[1].Whole, Is.False);
        Assert.That(nested[1].Parent, Is.EqualTo(0));
        Assert.That(nested[1].InTrueBranch, Is.False);
        Assert.That(nested[1].TrueValue?.Literal, Is.EqualTo("5"));
        Assert.That(nested[1].FalseValue?.Literal, Is.EqualTo("\"x"));
        Assert.That(_analyzer.Analyze("=IF(A1,B1)", "Summary").Ifs![0].FalseValue?.Literal, Is.EqualTo("FALSE"));
        Assert.That(_analyzer.Analyze("=IF(A1,B1,C1)+1", "Summary").Ifs![0].Whole, Is.False);
        Assert.That(_analyzer.Analyze("=IF(A1,IF(B1,1,2)+1,3)", "Summary").Ifs![1].Parent, Is.Null,
            "an IF inside a calculation is not the branch's result");
        Assert.That(_analyzer.Analyze("=IF(A1,B1:B3,C1)", "Summary").Ifs![0].TrueValue, Is.Null);
    }

    [Test]
    public void DescribesIfConditionsTheViewerCanTestAgainstSavedValues()
    {
        IfTest? TestOf(string formula) => _analyzer.Analyze(formula, "Summary").Ifs![0].Test;
        string Shape(IfTest test) => test.Op + "(" + string.Join(",",
            (test.Values ?? []).Select(v => v.Reference?.Addr ?? v.Literal ?? v.Call?.Function)
                .Concat((test.Tests ?? []).Select(Shape))) + ")";

        Assert.That(Shape(TestOf("=IF(TRUE,A1,B1)")!), Is.EqualTo("VALUE(TRUE)"));
        Assert.That(Shape(TestOf("=IF(A1=1,A2,A3)")!), Is.EqualTo("=(A1,1)"));
        Assert.That(Shape(TestOf("=IF(A1<>\"済\",A2)")!), Is.EqualTo("<>(A1,\"済)"));
        Assert.That(Shape(TestOf("=IF(A1>=-5,A2)")!), Is.EqualTo(">=(A1,-5)"));
        Assert.That(Shape(TestOf("=IF(AND(A1>0,OR(B1,NOT(ISBLANK(C1)))),1,2)")!),
            Is.EqualTo("AND(>(A1,0),OR(VALUE(B1),NOT(ISBLANK(C1))))"));
        Assert.That(Shape(TestOf("=IF(VLOOKUP(A1,D1:E9,2,FALSE)>10,1,2)")!), Is.EqualTo(">(VLOOKUP,10)"));
        Assert.That(TestOf("=IF(A1+B1>0,1,2)"), Is.Null, "arithmetic is not tested");
        Assert.That(TestOf("=IF(SUM(A1:A3)>0,1,2)"), Is.Null, "nor a function other than the ones listed");
        Assert.That(TestOf("=IF(AND(A1>0,A2+1>0),1,2)"), Is.Null, "a test is described only when every part of it is");
        Assert.That(TestOf("=IF(A1:A3,1,2)"), Is.Null, "a range is not one value");
        var dynamic = _analyzer.Analyze("=IF(A1,INDIRECT(\"B1\"),C1)", "Summary").Ifs![0];
        Assert.That(dynamic.WhenTrue.Operands.Any(o => o.Indirect is not null), Is.True);
    }

    [Test]
    public void KeepsExactSpansForEachSubstitutableOperand()
    {
        const string formula = " =ROUND( 'O''Brien'!$C$5 + A1*A1 + Rate, 1)+SUM(A1:C4)+INDIRECT(A2)+ROW(B1) ";
        var result = _analyzer.Analyze(formula, "Summary");
        Assert.That(result.Operands, Is.Not.Null);
        Assert.That(result.Operands!.Where(o => !o.LinkOnly && o.Indirect is null).Select(o => formula.Substring(o.Start, o.Length)), Is.EqualTo(["'O''Brien'!$C$5", "A1", "A1", "Rate"]));
        Assert.That((result.Operands![0].Sheet, result.Operands[0].Address), Is.EqualTo(("O'Brien", "C5")));
        Assert.That(result.Operands.Last(o => !o.LinkOnly && o.Indirect is null).Literal, Is.EqualTo("0.1"));
        Assert.That(_analyzer.Analyze("=SUM(A:A)", "Summary").Operands, Is.Null);
        Assert.That(_analyzer.Analyze("=INDIRECT(A2)", "Summary").Operands!.Count(o => o.Indirect is not null), Is.EqualTo(1));
    }

    // Compared, joined or chosen by IF: a text or TRUE/FALSE value can be shown in place of the cell.
    [TestCase("=IF(B1=\"済\",B2,B3)", "B1,B2,B3")]
    [TestCase("=B1&\"様\"", "B1")]
    [TestCase("=IFERROR(B1,\"-\")", "B1")]
    [TestCase("=B1", "B1")]
    [TestCase("=IF(AND(B1>0,B2<>\"\"),1,0)", "B1,B2")]
    // Arithmetic and SUM: only numbers, because text would change what the formula means.
    [TestCase("=B1+B2", "")]
    [TestCase("=IF(B1>0,SUM(B2,B3),B4*2)", "B1")]
    public void MarksOperandsWhereTextValuesCanBeShown(string formula, string textOperands)
    {
        var result = _analyzer.Analyze(formula, "Summary");
        var marked = result.Operands!.Where(o => o.AcceptsText).Select(o => o.Address);
        Assert.That(string.Join(",", marked), Is.EqualTo(textOperands));
    }

    // A range is one link to its top-left cell and carries its bounds.
    [TestCase("=SUM(A1:$C$4)", "A1:$C$4|A1|A1:C4")]
    [TestCase("=SUM('O''Brien'!c4:a1)+B2", "'O''Brien'!c4:a1|A1|A1:C4")]
    // Where no value is shown (VLOOKUP, ROW, OFFSET), cells and ranges are still linked.
    [TestCase("=VLOOKUP(B1,A1:B4,2,0)", "B1|B1|,A1:B4|A1|A1:B4")]
    [TestCase("=ROW(C3)+OFFSET(D4,1,0)", "C3|C3|,D4|D4|")]
    // Whole rows and columns have no cell to go to.
    [TestCase("=SUM(A:A)", "")]
    [TestCase("=SUM(3:5)", "")]
    public void LinksReferencesThatAreKeptAsWritten(string formula, string expected)
    {
        var result = _analyzer.Analyze(formula, "Summary");
        var links = (result.Operands ?? []).Where(o => o.LinkOnly)
            .Select(o => formula.Substring(o.Start, o.Length) + "|" + o.Address + "|" + o.Range);
        Assert.That(string.Join(",", links), Is.EqualTo(expected));
    }

    [TestCase("=LOG10(A1)*LN(A2)", "A1,A2", "")]
    [TestCase("=CEILING.MATH(A1,10)+_xlfn.CEILING.MATH(A2)+_xlfn._xlws.FLOOR.MATH(A3)", "A1,A2,A3", "")]
    [TestCase("=EOMONTH(DATE(A1,A2,1),0)", "A1,A2", "")]
    // Text functions read their arguments as text, so a text value may be shown there.
    [TestCase("=LEFT(A1,A2)&UPPER(A3)", "A1,A2,A3", "A1,A2,A3")]
    // Functions that use the reference itself or want a range: left as written.
    [TestCase("=ROW(A1)+COUNTIF(A2,\">0\")+VLOOKUP(A3,B1:C9,2,0)", "", "")]
    public void ShowsValuesInsideFunctionsThatOnlyUseValues(string formula, string substituted, string textAllowed)
    {
        var operands = (_analyzer.Analyze(formula, "Summary").Operands ?? [])
            .Where(o => !o.LinkOnly && o.Indirect is null && o.Address is not null).ToArray();
        Assert.That(string.Join(",", operands.Select(o => o.Address)), Is.EqualTo(substituted));
        Assert.That(string.Join(",", operands.Where(o => o.AcceptsText).Select(o => o.Address)), Is.EqualTo(textAllowed));
    }

    [Test]
    public void LinksDefinedNamesToTheRangeTheyNameAndShowsConstantsAsValues()
    {
        // Outside Summary, Amount is the workbook-level 'Input Data'!$A$2:$A$5.
        const string formula = "=SUM(Amount)*Rate+COUNTIF(Moving,1)";
        var result = _analyzer.Analyze(formula, "Last");
        var amount = Enumerable.Single(result.Operands!, o => o.LinkOnly);
        Assert.That((formula.Substring(amount.Start, amount.Length), amount.Sheet, amount.Address, amount.Range), Is.EqualTo(("Amount", "Input Data", "A2", "A2:A5")));
        Assert.That(Enumerable.Single(result.Operands!, o => o.Literal is not null).Literal, Is.EqualTo("0.1"));
    }

    [Test]
    public void ReadsFunctionNamesThatLookLikeCellAddresses()
    {
        // LOG10, ATAN2 and DAYS360 are also valid addresses; the parser hands them over as "a cell called".
        var result = _analyzer.Analyze("=LOG10(A1)+ATAN2(A1,A2)+DAYS360(A1,A2)", "Summary");
        Assert.That(result.Warnings, Is.Empty);
        Assert.That(result.Refs.Select(r => r.Addr), Is.EqualTo(["A1", "A2"]));
    }

    // Text, numbers and single cells joined with &: the viewer rebuilds the address from saved values.
    [TestCase("=INDIRECT(\"B3\")", "INDIRECT(\"B3\")", "B3")]
    [TestCase("=INDIRECT(\"'\"&'Input Data'!b7&\"'!E5\")*2", "INDIRECT(\"'\"&'Input Data'!b7&\"'!E5\")", "'|Input Data!B7|'!E5")]
    [TestCase("=SUM(INDIRECT(\"A\"&2,TRUE))", "INDIRECT(\"A\"&2,TRUE)", "A|2")]
    // R1C1 style, other functions in the address, or a range as a piece: left as written.
    [TestCase("=INDIRECT(\"R1C1\",FALSE)", null, null)]
    [TestCase("=INDIRECT(\"A\"&ROW())", null, null)]
    [TestCase("=INDIRECT(A1:A2)", null, null)]
    public void ReadsTheAddressPiecesOfIndirect(string formula, string? call, string? pieces)
    {
        var result = _analyzer.Analyze(formula, "Summary");
        var indirect = result.Operands?.SingleOrDefault(o => o.Indirect is not null);
        Assert.That(indirect is null ? null : formula.Substring(indirect.Start, indirect.Length), Is.EqualTo(call));
        Assert.That(indirect is null
            ? null
            : string.Join("|", indirect.Indirect!.Select(p => p.Text ?? $"{p.Sheet}!{p.Address}")), Is.EqualTo(pieces));
        Assert.That(result.Warnings.Any(w => w.StartsWith("INDIRECT", StringComparison.Ordinal)), Is.True);
    }

    [TestCase("=COUNTIF(INDIRECT(\"B3:B8\"),\">0\")")]
    [TestCase("=VLOOKUP(A1,INDIRECT(\"B3:B8\"),1,FALSE)")]
    public void CollectsIndirectInsideReferenceTakingFunctionsWithoutReplacingTheCall(string formula)
    {
        var operand = Enumerable.Single(_analyzer.Analyze(formula, "Summary").Operands!, o => o.Indirect is not null);
        Assert.That(operand.LinkOnly, Is.True);
        Assert.That(Enumerable.Single(operand.Indirect!).Text, Is.EqualTo("B3:B8"));
        Assert.That(formula.Substring(operand.Start, operand.Length), Is.EqualTo("INDIRECT(\"B3:B8\")"));
    }

    [Test]
    public void OmitsTheTextFlagFromJsonWhenItIsFalse()
    {
        var options = new System.Text.Json.JsonSerializerOptions(System.Text.Json.JsonSerializerDefaults.Web);
        Assert.That(System.Text.Json.JsonSerializer.Serialize(new FormulaOperand(0, 2, "S", "A1", null), options), Does.Not.Contain("acceptsText"));
        Assert.That(System.Text.Json.JsonSerializer.Serialize(new FormulaOperand(0, 2, "S", "A1", null, true), options), Does.Contain("\"acceptsText\":true"));
    }

    [Test]
    public void FormatsExcelValuesWithoutChangingTheRawValue()
    {
        var format = new ExcelCellFormatter(CultureInfo.GetCultureInfo("ja-JP"), false);
        Assert.That(format.Format(1234.5, "", 4), Is.EqualTo("1,234.50"));
        Assert.That(format.Format(0.125, "0.0%", 0), Is.EqualTo("12.5%"));
        Assert.That(format.Format(1250, "\"¥\"#,##0", 0), Is.EqualTo("¥1,250"));
        Assert.That(format.Format(-1250, "#,##0;(#,##0)", 0), Is.EqualTo("(1,250)"));
        Assert.That(format.Format(new DateTime(2026, 12, 9), "yyyy\"年\"mm\"月\"dd\"日\"", 0), Is.EqualTo("2026年12月09日"));
        Assert.That(format.Format(new DateTime(2026, 12, 9), "", 14), Is.EqualTo("2026/12/9"));
        Assert.That(format.Format(12, "0000", 0), Is.EqualTo("0012"));
        Assert.That(format.Format(TimeSpan.FromHours(36), "[h]:mm:ss", 0), Is.EqualTo("36:00:00"));
        Assert.That(format.Format(default, "0000", 0), Is.Null);
        Assert.That(new ExcelCellFormatter(CultureInfo.GetCultureInfo("ja-JP"), true).Format(0, "yyyy-mm-dd", 0), Is.EqualTo("1904-01-01"));
    }
}
