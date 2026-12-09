namespace CellTrace.Application.Workbooks;

internal static class WorkbookLimits
{
    public const int MaximumCellCount = 100_000;
    public const long MaximumFileBytes = 100L * 1024 * 1024;

    public static WorkbookNotSupportedException TooManyCells() =>
        new("現バージョンでは値の入ったセルが10万件を超えるブックは表示できません。");

    public static WorkbookNotSupportedException FileTooLarge() =>
        new("ファイルサイズが100MBを超えるブックは表示できません。");
}
