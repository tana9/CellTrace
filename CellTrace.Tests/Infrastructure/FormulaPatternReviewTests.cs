using CellTrace.Domain.Workbooks;
using CellTrace.Infrastructure.Excel;
using NUnit.Framework;

namespace CellTrace.Tests.Infrastructure;

public sealed class FormulaPatternReviewTests
{
    [Test]
    public void FindsOnlyTheDifferentRowInsideARepeatedPattern()
    {
        var cells = new[] { Formula("E4", "=C4*$D$1"), Formula("E5", "=C4*$D$1"), Formula("E6", "= C6 * $D$1") };
        var result = Enumerable.Single(FormulaPatternReview.Find("Sales", cells));
        Assert.That(result, Is.EqualTo(new FormulaReviewFinding("E5", FormulaReviewKind.FormulaMismatch, "=C5*$D$1", "E4", "E6")));
    }

    [Test]
    public void FindsNumericOverridesButNotBlanksOrMismatchedNeighbors()
    {
        var cells = new[]
        {
            Formula("E4","=C4*D4"), Number("E5"), Formula("E6","=C6*D6"),
            Formula("F4","=C4*D4"), Number("F5"), Formula("F6","=C6+D6"),
            Formula("G4","=C4*D4"), Formula("G6","=C6*D6"),
            Formula("H4","=INDIRECT(C4)"), Number("H5"), Formula("H6","=INDIRECT(C6)"),
            Formula("I4","='Other'!C4"), Number("I5"), Formula("I6","='Other'!C6")
        };
        var result = Enumerable.Single(FormulaPatternReview.Find("Sales", cells));
        Assert.That(result, Is.EqualTo(new FormulaReviewFinding("E5", FormulaReviewKind.ManualNumber, "=C5*D5", "E4", "E6")));
    }

    [Test]
    public void DoesNotTreatOrdinaryCopiesOrFormattingDifferencesAsDeviations()
    {
        var cells = new[] { Formula("E4", "=SUM(C4,D4)"), Formula("E5", "=sum( C5, D5 )"), Formula("E6", "=SUM(C6,D6)") };
        Assert.That(FormulaPatternReview.Find("Sales", cells), Is.Empty);
    }

    private static CellSnapshot Formula(string address, string formula) =>
        new(address, formula, null, CellValueType.Number, CellValueState.MissingCache, "", 0,
            Analysis: new FormulaReferenceAnalyzer(["Sales", "Other"], []).Analyze(formula, "Sales"));

    private static CellSnapshot Number(string address) => new(address, null, "42", CellValueType.Number, CellValueState.Input, "", 0);
}
