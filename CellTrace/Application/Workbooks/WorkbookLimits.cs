namespace CellTrace.Application.Workbooks;

internal static class WorkbookLimits
{
    public const int MaximumCellCount = 100_000;

    public static NotSupportedException TooManyCells() =>
        new("現バージョンでは値の入ったセルが10万件を超えるブックは表示できません。");
}
