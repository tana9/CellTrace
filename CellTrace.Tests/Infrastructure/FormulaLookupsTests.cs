using CellTrace.Domain.Workbooks;
using CellTrace.Infrastructure.Excel;
using NUnit.Framework;

namespace CellTrace.Tests.Infrastructure;

public sealed class FormulaLookupsTests
{
    private readonly FormulaReferenceAnalyzer _analyzer = new(
        ["集計", "商品"],
        [new NameSnapshot("税区分", null, "=\"軽減\""), new NameSnapshot("商品表", null, "商品!$A$2:$C$9")]);

    private static string Describe(LookupArgument argument) => argument switch
    {
        { Literal: { } literal } => literal,
        { Reference: { } reference } => reference.Sheet + "!" + reference.Addr,
        { Call: { } call } => call.Function + "(" + string.Join(",", call.Arguments.Select(Describe)) + ")",
        _ => "?"
    };

    [Test]
    public void DescribesALookupsArgumentsAndWhetherItIsTheWholeFormula()
    {
        var call = _analyzer.Analyze("=VLOOKUP(B2,商品表,3,FALSE)", "集計").Lookups!.Single();
        Assert.That(call.Function, Is.EqualTo("VLOOKUP"));
        Assert.That(call.Whole, Is.True);
        Assert.That(call.Arguments.Select(Describe), Is.EqualTo(["集計!B2", "商品!A2:C9", "3", "FALSE"]));
    }

    [Test]
    public void KeepsNestedCallsMinusSignsAndNamedTextConstants()
    {
        var lookups = _analyzer.Analyze(
            "=1+VLOOKUP(税区分,商品!A:C,MATCH(\"単価\",商品!A1:C1,0),TRUE)+MATCH(B2*2,商品!B2:B9,-1)", "集計").Lookups!;
        Assert.That(lookups.Select(c => (c.Function, c.Whole)), Is.EqualTo([("VLOOKUP", false), ("MATCH", false)]));
        Assert.That(lookups[0].Arguments.Select(Describe),
            Is.EqualTo(["\"軽減", "商品!A:C", "MATCH(\"単価,商品!A1:C1,0)", "TRUE"]));
        // A calculated key cannot be read from the saved values; the minus sign stays with its number.
        Assert.That(lookups[1].Arguments.Select(Describe), Is.EqualTo(["?", "商品!B2:B9", "-1"]));
    }

    [Test]
    public void LeavesFormulasWithoutLookupsAlone()
    {
        Assert.That(_analyzer.Analyze("=SUM(商品!B2:B9)", "集計").Lookups, Is.Null);
    }

    [Test]
    public void DescribesIndexAndOffsetWithTheMatchInside()
    {
        var lookups = _analyzer.Analyze(
            "=INDEX(商品!C2:C9,MATCH(B2,商品!A2:A9,0))+SUM(OFFSET(商品!A1,1,2,3))", "集計").Lookups!;
        Assert.That(lookups.Select(c => c.Function), Is.EqualTo(["INDEX", "OFFSET"]));
        Assert.That(lookups[0].Arguments.Select(Describe), Is.EqualTo(["商品!C2:C9", "MATCH(集計!B2,商品!A2:A9,0)"]));
        Assert.That(lookups[1].Arguments.Select(Describe), Is.EqualTo(["商品!A1", "1", "2", "3"]));
    }
}
