using System.Globalization;
using CellTrace.Domain.Workbooks;

namespace CellTrace.Infrastructure.Reports;

internal sealed class ReportIndex(WorkbookSnapshot workbook)
{
    private readonly Dictionary<string, int> sheetNumbers = workbook.Sheets.Select((sheet, i) => (sheet.Name, i))
        .ToDictionary(entry => entry.Name, entry => entry.i, StringComparer.OrdinalIgnoreCase);

    internal HashSet<string>[] CollectTargets()
    {
        var targets = workbook.Sheets.Select(_ => new HashSet<string>(StringComparer.OrdinalIgnoreCase)).ToArray();
        foreach (var sheet in workbook.Sheets)
            foreach (var cell in sheet.Cells)
            {
                if (cell.Analysis is not { } analysis)
                    continue;

                foreach (var reference in analysis.Refs)
                    if (TryResolve(reference, out var number, out var address))
                        targets[number].Add(address);
            }
        return targets;
    }

    internal bool TryResolve(FormulaReference reference, out int sheet, out string address)
    {
        sheet = -1;
        address = "";
        if (reference.Sheet is null || reference.R1 is < 1 or > 1048576 || reference.C1 is < 1 or > 16384
            || !sheetNumbers.TryGetValue(reference.Sheet, out sheet))
            return false;

        address = ToAddress(reference.R1, reference.C1);
        return true;
    }

    internal static (int Row, int Column) SortKey(string address)
    {
        var column = 0;
        var i = 0;
        while (i < address.Length && address[i] is >= 'A' and <= 'Z')
            column = column * 26 + address[i++] - 'A' + 1;

        return (int.Parse(address.AsSpan(i), CultureInfo.InvariantCulture), column);
    }

    internal static string ToAddress(int row, int column)
    {
        Span<char> letters = stackalloc char[3];
        var offset = letters.Length;
        while (column > 0)
        {
            column--;
            letters[--offset] = (char)('A' + column % 26);
            column /= 26;
        }
        return string.Concat(letters[offset..], row.ToString(CultureInfo.InvariantCulture));
    }
}
