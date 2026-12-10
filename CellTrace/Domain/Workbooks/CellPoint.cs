using System.Globalization;

namespace CellTrace.Domain.Workbooks;

/// <summary>A cell's row and column on a sheet, both counted from 1, as in Excel.</summary>
internal readonly record struct CellPoint(int Row, int Column)
{
    public const int MaxRow = 1_048_576;
    public const int MaxColumn = 16_384;

    public CellPoint Above => this with { Row = Row - 1 };

    public CellPoint Below => this with { Row = Row + 1 };

    /// <summary>The A1 address such as C5.</summary>
    public string ToA1()
    {
        Span<char> letters = stackalloc char[3];
        var start = letters.Length;
        for (var column = Column; column > 0; column = (column - 1) / 26)
            letters[--start] = (char)('A' + (column - 1) % 26);
        return string.Concat(letters[start..], Row.ToString(CultureInfo.InvariantCulture));
    }

    /// <summary>
    /// Reads a plain A1 address such as C5 or c5, without $ and without a sheet; false when it is not one cell on
    /// the sheet.
    /// </summary>
    public static bool TryParse(ReadOnlySpan<char> address, out CellPoint point)
    {
        point = default;
        var i = 0;
        var column = 0;
        while (i < address.Length && char.ToUpperInvariant(address[i]) is >= 'A' and <= 'Z')
        {
            if (i == 3)
                return false;
            column = column * 26 + (char.ToUpperInvariant(address[i++]) - 'A' + 1);
        }
        var row = address[i..];
        if (column is < 1 or > MaxColumn || row.IsEmpty || row.Length > 7 || row[0] is < '1' or > '9'
            || !int.TryParse(row, NumberStyles.None, CultureInfo.InvariantCulture, out var number) || number > MaxRow)
            return false;
        point = new(number, column);
        return true;
    }
}
