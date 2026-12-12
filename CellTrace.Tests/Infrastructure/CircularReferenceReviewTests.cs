using CellTrace.Application.Workbooks;
using CellTrace.Domain.Workbooks;
using CellTrace.Infrastructure.Excel;
using NUnit.Framework;

namespace CellTrace.Tests.Infrastructure;

public sealed class CircularReferenceReviewTests
{
    private static readonly FormulaReferenceAnalyzer Analyzer = new(["集計", "明細"], []);

    private static CellSnapshot Formula(string sheet, string address, string formula) =>
        new(address, formula, "0", CellValueType.Number, CellValueState.Cached, "", 0,
            Analysis: Analyzer.Analyze(formula, sheet));

    private static CellSnapshot Number(string address) => new(address, null, "1", CellValueType.Number, CellValueState.Input, "", 0);

    private static WorkbookSnapshot Book(CellSnapshot[] summary, CellSnapshot[] details) =>
        new("loop.xlsx", [new SheetSnapshot("集計", summary, []), new SheetSnapshot("明細", details, [])], []);

    [Test]
    public void FlagsEveryCellOfALoopAcrossSheetsWithTheOthers()
    {
        var loops = CircularReferenceReview.Find(Book(
            [Formula("集計", "B2", "=明細!C9*2"), Formula("集計", "B3", "=B2+1")],
            [Formula("明細", "C3", "=集計!B2"), Formula("明細", "C9", "=SUM(C3:C8)"), Number("C4")]));
        Assert.That(loops["集計"].Select(f => (f.Address, f.Kind)),
            Is.EqualTo([("B2", FormulaReviewKind.CircularReference)]), "B3 only reads the loop");
        Assert.That(loops["集計"][0].Cells, Is.EqualTo(["明細!C3", "明細!C9"]));
        Assert.That(loops["明細"].Select(f => f.Address), Is.EqualTo(["C3", "C9"]));
        Assert.That(loops["明細"][1].Cells, Is.EqualTo(["集計!B2", "明細!C3"]));
    }

    [Test]
    public void FlagsAFormulaThatRefersToItself()
    {
        var loops = CircularReferenceReview.Find(Book([Formula("集計", "A1", "=SUM(A1:A5)")], []));
        Assert.That(loops["集計"].Single().Cells, Is.Empty);
    }

    [Test]
    public void LeavesChainsWithoutLoopsAlone()
    {
        Assert.That(CircularReferenceReview.Find(Book(
            [Formula("集計", "A1", "=明細!A1"), Formula("集計", "A2", "=A1+明細!A1")],
            [Formula("明細", "A1", "=B1"), Number("B1")])), Is.Empty);
    }

    [Test]
    public void ShowsALoopBeforeTheSheetsOwnFindingsForTheSameCell()
    {
        var review = new ReviewWorkbook(new SumRangeReview());
        var reviewed = review.Execute(Book([Formula("集計", "A3", "=SUM(A1:A3)"), Number("A1"), Number("A2"), Number("A4")], []));
        Assert.That(reviewed.Sheets[0].ReviewFindings!.Single().Kind, Is.EqualTo(FormulaReviewKind.CircularReference));
    }
}
