using CellTrace.Domain.Workbooks;

namespace CellTrace.Application.Workbooks;

internal static class WorkbookLimits
{
    public const int MaximumCellCount = 100_000;
    public const long MaximumFileBytes = 100L * 1024 * 1024;

    /// <summary>How many cells with a fill but no value one sheet sends, beyond the cells with values.</summary>
    public const int MaximumFilledBlankCellsPerSheet = 10_000;

    /// <summary>How many values kept from other workbooks are sent, and how long their text may be in total.</summary>
    public const int MaximumExternalCells = 50_000;
    public const int MaximumExternalTextLength = 1_000_000;

    /// <summary>Whether the cell counts towards <see cref="MaximumCellCount"/>: a fill alone does not.</summary>
    public static bool Counts(CellSnapshot cell) =>
        cell.ValueState != CellValueState.Blank || cell.Formula is not null || cell.Annotations is { Length: > 0 };

    public static WorkbookNotSupportedException TooManyCells() =>
        new("現バージョンでは値の入ったセルが10万件を超えるブックは表示できません。");

    public static WorkbookNotSupportedException FileTooLarge() =>
        new("ファイルサイズが100MBを超えるブックは表示できません。");
}
