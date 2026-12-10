using CellTrace.Domain.Workbooks;
using NUnit.Framework;

namespace CellTrace.Tests.Domain;

public sealed class CellPointTests
{
    [TestCase("A1", 1, 1)]
    [TestCase("c5", 5, 3)]
    [TestCase("Z9", 9, 26)]
    [TestCase("AA10", 10, 27)]
    [TestCase("XFD1048576", 1048576, 16384)]
    public void ReadsAndWritesA1(string address, int row, int column)
    {
        Assert.That(CellPoint.TryParse(address, out var point), Is.True);
        Assert.That(point, Is.EqualTo(new CellPoint(row, column)));
        Assert.That(point.ToA1(), Is.EqualTo(address.ToUpperInvariant()));
    }

    [TestCase("")]
    [TestCase("A")]
    [TestCase("1")]
    [TestCase("A0")]
    [TestCase("A01")]
    [TestCase("$A$1")]
    [TestCase("A1:B2")]
    [TestCase("XFE1")]
    [TestCase("AAAA1")]
    [TestCase("A1048577")]
    public void RejectsWhatIsNotOneCell(string address) => Assert.That(CellPoint.TryParse(address, out _), Is.False);

    [Test]
    public void NeighboursShareTheColumn()
    {
        var cell = new CellPoint(5, 3);
        Assert.That((cell.Above, cell.Below), Is.EqualTo((new CellPoint(4, 3), new CellPoint(6, 3))));
    }

    [Test]
    public void TableKnowsItsDataRowsAndCells()
    {
        var table = new TableSnapshot("売上", [new("日付", null), new("金額", null)],
            FirstRow: 3, LastRow: 10, FirstColumn: 2, HasHeader: true, HasTotals: true);

        Assert.That(table.LastColumn(), Is.EqualTo(3));
        Assert.That(table.DataRows(), Is.EqualTo((4, 9)));
        Assert.That(table.Contains(new CellPoint(3, 2)), Is.True);
        Assert.That(table.Contains(new CellPoint(10, 3)), Is.True);
        Assert.That(table.Contains(new CellPoint(11, 3)), Is.False);
        Assert.That(table.Contains(new CellPoint(5, 4)), Is.False);
    }

    [Test]
    public void SheetNamesIgnoreLetterCase() =>
        Assert.That(SheetNameComparison.Same("Sales", "SALES") && !SheetNameComparison.Same("Sales", "Sales2"), Is.True);
}
