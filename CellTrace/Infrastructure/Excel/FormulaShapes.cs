using ClosedXML.Excel;
using ClosedXML.Parser;

namespace CellTrace.Infrastructure.Excel;

/// <summary>
/// Numbers one sheet's formulas by their R1C1 form, so a formula copied down or across gets the number of
/// the one it was copied from. Spacing and letter case outside text do not count.
/// </summary>
internal sealed class FormulaShapes
{
    private readonly Dictionary<string, int> _ids = new(StringComparer.Ordinal);

    /// <summary>The cell's shape number; null for a cell without a formula or one whose R1C1 form is unknown.</summary>
    public int? Of(IXLCell cell)
    {
        if (!cell.HasFormula)
            return null;
        string r1c1;
        try
        {
            r1c1 = cell.FormulaR1C1;
        }
        catch (Exception ex) when (ex is ParsingException or ArgumentException or FormatException or InvalidOperationException)
        {
            return null;
        }
        if (string.IsNullOrEmpty(r1c1))
            return null;
        var key = FormulaPatternReview.NormalizeTokenSpacing(r1c1);
        if (!_ids.TryGetValue(key, out var id))
            _ids.Add(key, id = _ids.Count + 1);
        return id;
    }
}
