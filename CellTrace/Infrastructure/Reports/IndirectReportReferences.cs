using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using CellTrace.Domain.Workbooks;

namespace CellTrace.Infrastructure.Reports;

/// <summary>Mirrors the viewer's bounded A1-style INDIRECT resolution for reports without JavaScript.</summary>
internal static partial class IndirectReportReferences
{
    private const string Alias = "INDIRECT（保存値から）";

    internal static WorkbookSnapshot IncludeSavedTargets(WorkbookSnapshot workbook)
    {
        var cells = new Dictionary<string, Dictionary<string, CellSnapshot>>(StringComparer.OrdinalIgnoreCase);
        var sheets = workbook.Sheets.ToDictionary(sheet => sheet.Name, StringComparer.OrdinalIgnoreCase);
        return workbook with { Sheets = workbook.Sheets.Select(AppendSheetTargets).ToArray() };

        SheetSnapshot AppendSheetTargets(SheetSnapshot sheet) => sheet with
        {
            Cells = sheet.Cells.Select(cell =>
            {
                if (cell.Analysis is not { Operands: { } operands } analysis || !operands.Any(o => o.Indirect is not null))
                    return cell;

                var references = analysis.Refs.ToList();
                var added = false;
                foreach (var operand in operands)
                {
                    if (operand.Indirect is not { } pieces || Resolve(sheet.Name, pieces) is not { } target
                        || references.Any(reference => reference.Sheet == target.Sheet && reference.Addr == target.Addr))
                        continue;
                    references.Add(target);
                    added = true;
                }
                return added ? cell with { Analysis = analysis with { Refs = references.ToArray() } } : cell;
            }).ToArray()
        };

        FormulaReference? Resolve(string formulaSheet, IReadOnlyList<IndirectPart> pieces)
        {
            var address = new StringBuilder();
            foreach (var piece in pieces)
            {
                if (piece.Text is not null)
                {
                    address.Append(piece.Text);
                    continue;
                }
                // If a sheet is excluded from the report we cannot assume its address fragment was blank.
                if (piece.Sheet is null || piece.Address is null || !sheets.TryGetValue(piece.Sheet, out var input))
                    return null;
                if (!cells.TryGetValue(input.Name, out var inputs))
                    cells[input.Name] = inputs = input.Cells.ToDictionary(cell => cell.Address, StringComparer.OrdinalIgnoreCase);
                var source = inputs.GetValueOrDefault(piece.Address);
                if (source is { ValueState: CellValueState.MissingCache } or { ValueType: CellValueType.Error })
                    return null;
                if (source is not null && source.ValueState != CellValueState.Blank)
                    address.Append(source.ValueType == CellValueType.Boolean ? source.Value?.ToUpperInvariant() : source.Value);
            }

            var match = TargetAddress().Match(address.ToString().Trim());
            if (!match.Success)
                return null;
            var quoted = match.Groups["quoted"];
            var unquoted = match.Groups["sheet"];
            var targetName = quoted.Success ? quoted.Value.Replace("''", "'", StringComparison.Ordinal) :
                unquoted.Success ? unquoted.Value : formulaSheet;
            if (!sheets.TryGetValue(targetName, out var target)
                || !TryPoint(match.Groups["first"].ValueSpan, out var first))
                return null;

            var last = first;
            if (match.Groups["last"] is { Success: true } group && !TryPoint(group.ValueSpan, out last))
                return null;

            var r1 = Math.Min(first.Row, last.Row);
            var r2 = Math.Max(first.Row, last.Row);
            var c1 = Math.Min(first.Column, last.Column);
            var c2 = Math.Max(first.Column, last.Column);
            var start = ReportIndex.ToAddress(r1, c1);
            var range = r1 == r2 && c1 == c2 ? start : start + ":" + ReportIndex.ToAddress(r2, c2);
            return new(target.Name, range, r1, r2, c1, c2, Alias);
        }
    }

    private static bool TryPoint(ReadOnlySpan<char> address, out (int Row, int Column) point)
    {
        point = default;
        if (address[0] == '$')
            address = address[1..];
        var length = 0;
        var column = 0;
        while (length < address.Length && char.IsAsciiLetter(address[length]))
            column = column * 26 + char.ToUpperInvariant(address[length++]) - 'A' + 1;
        var rowText = address[length..];
        if (rowText[0] == '$')
            rowText = rowText[1..];
        if (!int.TryParse(rowText, NumberStyles.None, CultureInfo.InvariantCulture, out var row)
            || row is < 1 or > 1048576 || column is < 1 or > 16384)
            return false;
        point = (row, column);
        return true;
    }

    [GeneratedRegex("""\A(?:(?:'(?<quoted>(?:[^']|'')+)'|(?<sheet>[^!'"]+))!)?(?<first>\$?[A-Za-z]{1,3}\$?[1-9][0-9]{0,6})(?::(?<last>\$?[A-Za-z]{1,3}\$?[1-9][0-9]{0,6}))?\z""", RegexOptions.CultureInvariant)]
    private static partial Regex TargetAddress();
}
