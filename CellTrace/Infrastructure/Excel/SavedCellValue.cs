using ClosedXML.Excel;

namespace CellTrace.Infrastructure.Excel;

internal static class SavedCellValue
{
    /// <summary>
    /// The value saved in the file: a formula's cached result, or what was typed. Never read Value for a formula:
    /// ClosedXML can calculate it instead of giving the saved result, and CellTrace does not calculate.
    /// </summary>
    public static XLCellValue SavedValue(this IXLCell cell) => cell.HasFormula ? cell.CachedValue : cell.Value;
}
