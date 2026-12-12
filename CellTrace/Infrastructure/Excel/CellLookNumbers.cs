using CellTrace.Domain.Workbooks;

namespace CellTrace.Infrastructure.Excel;

/// <summary>Numbers each distinct look of a sheet's cells, so that a cell carries only its look's number.</summary>
internal sealed class CellLookNumbers
{
    private readonly Dictionary<CellStyleSnapshot, int> _ids = [];
    private readonly List<CellStyleSnapshot> _looks = [];

    /// <summary>The looks numbered so far, in number order; none when every cell looks plain.</summary>
    public CellStyleSnapshot[]? Looks => _looks.Count == 0 ? null : [.. _looks];

    /// <summary>The look's number, or none for Excel's plain look, which needs none.</summary>
    public int? Number(CellStyleSnapshot look)
    {
        if (IsPlain(look))
            return null;
        if (!_ids.TryGetValue(look, out var id))
        {
            id = _looks.Count;
            _ids.Add(look, id);
            _looks.Add(look);
        }
        return id;
    }

    public static bool IsPlain(CellStyleSnapshot look) => look == new CellStyleSnapshot();
}
