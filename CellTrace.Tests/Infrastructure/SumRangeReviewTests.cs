using CellTrace.Application.Workbooks;
using CellTrace.Domain.Workbooks;
using CellTrace.Infrastructure.Excel;
using NUnit.Framework;

namespace CellTrace.Tests.Infrastructure;

public sealed class SumRangeReviewTests
{
    [Test]
    public void FindsARowAddedBetweenTheRangeAndTheTotal()
    {
        var finding = Single(Number("E3"), Number("E4"), Number("E5"), Number("E6"), Sum("E7", "=SUM(E3:E5)"));
        Assert.That(finding, Is.EqualTo(new FormulaReviewFinding("E7", FormulaReviewKind.SumRangeGap, "=SUM(E3:E6)", "", "")
        {
            Cells = ["E6"],
        }).Using<FormulaReviewFinding>(SameFinding));
    }

    [Test]
    public void FindsRowsAddedBelowARangeTotalledAboveIt()
    {
        var finding = Single(Sum("C2", "=SUM(C3:C4)"), Number("C3"), Number("C4"), Number("C5"), Number("C6"));
        Assert.That(finding.Kind, Is.EqualTo(FormulaReviewKind.SumRangeGap));
        Assert.That(finding.Cells, Is.EqualTo(new[] { "C5", "C6" }));
        Assert.That(finding.ExpectedFormula, Is.EqualTo("=SUM(C3:C6)"));
    }

    [Test]
    public void FindsAColumnLeftOutOfARowTotal()
    {
        var finding = Single(Number("B2"), Number("C2"), Number("D2"), Sum("E2", "=SUM(B2:C2)"));
        Assert.That(finding.Cells, Is.EqualTo(new[] { "D2" }));
        Assert.That(finding.ExpectedFormula, Is.EqualTo("=SUM(B2:D2)"));
    }

    [Test]
    public void LeavesHeadingsAboveATotalledColumnAndCompleteRangesAlone()
    {
        // A year above the column is a number too; only the side facing the total is read before the range.
        var review = Find(Number("E2"), Number("E3"), Number("E4"), Sum("E5", "=SUM(E3:E4)"),
            Text("F2"), Number("F3"), Number("F4"), Sum("F6", "=SUM(F3:F4)"));
        Assert.That(review, Is.Empty);
    }

    [Test]
    public void SuggestsNoFormulaWhenTheRangeIsANamedRange()
    {
        var finding = Single(Number("E3"), Number("E4"), Number("E5"), Sum("E6", "=SUM(明細)"));
        Assert.That(finding.ExpectedFormula, Is.Empty);
        Assert.That(finding.Cells, Is.EqualTo(new[] { "E5" }));
    }

    [Test]
    public void FindsASubtotalCountedAgainInTheGrandTotal()
    {
        var finding = Single(Number("E3"), Number("E4"), Sum("E5", "=SUM(E3:E4)"),
            Number("E6"), Number("E7"), Sum("E8", "=SUM(E6:E7)"), Sum("E9", "=SUM(E3:E8)"));
        Assert.That(finding.Address, Is.EqualTo("E9"));
        Assert.That(finding.Kind, Is.EqualTo(FormulaReviewKind.SumIncludesSubtotal));
        Assert.That(finding.Cells, Is.EqualTo(new[] { "E5", "E8" }));
    }

    [Test]
    public void LeavesATotalOfSubtotalsAlone()
    {
        var review = Find(Number("E3"), Number("E4"), Sum("E5", "=SUM(E3:E4)"),
            Number("E6"), Number("E7"), Sum("E8", "=SUM(E6:E7)"), Sum("E9", "=SUM(E5,E8)"));
        Assert.That(review, Is.Empty);
    }

    [Test]
    public void LeavesSumsOfOtherSheetsAlone()
    {
        var review = Find(Number("E3"), Number("E4"), Number("E5"), Sum("E6", "=SUM(Other!E3:E4)"));
        Assert.That(review, Is.Empty);
    }

    private static bool SameFinding(FormulaReviewFinding a, FormulaReviewFinding b) =>
        a with { Cells = null } == b with { Cells = null } && (a.Cells ?? []).SequenceEqual(b.Cells ?? []);

    private static FormulaReviewFinding Single(params CellSnapshot[] cells) => Find(cells).Single();

    private static FormulaReviewFinding[] Find(params CellSnapshot[] cells) =>
        new SumRangeReview().Find(new SheetSnapshot("Sales", cells, []));

    private static CellSnapshot Sum(string address, string formula) =>
        new(address, formula, "10", CellValueType.Number, CellValueState.Cached, "", 0,
            Analysis: new FormulaReferenceAnalyzer(["Sales", "Other"], [new NameSnapshot("明細", null, "Sales!$E$3:$E$4")])
                .Analyze(formula, "Sales"));

    private static CellSnapshot Number(string address) => new(address, null, "42", CellValueType.Number, CellValueState.Input, "", 0);

    private static CellSnapshot Text(string address) => new(address, null, "計", CellValueType.Text, CellValueState.Input, "", 0);
}
