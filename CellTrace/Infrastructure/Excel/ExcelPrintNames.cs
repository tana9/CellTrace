using System.IO;
using System.Text.RegularExpressions;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Spreadsheet;

namespace CellTrace.Infrastructure.Excel;

/// <summary>
/// Removes the print area and print titles that ClosedXML cannot load, so such a workbook still opens.
/// ClosedXML splits these two names into sheet and range at every comma and "!", so a print area that grows with
/// its data, such as <c>明細!$A$1:INDEX(明細!$A:$A,COUNTA(明細!$A:$A))</c>, makes it look for a sheet
/// named <c>明細!$A$1:INDEX(明細</c> and stop loading. CellTrace does not use print settings, so leaving
/// them out changes nothing it shows.
/// </summary>
internal static partial class ExcelPrintNames
{
    private static readonly string[] PrintNames = ["_xlnm.Print_Area", "_xlnm.Print_Titles"];

    /// <summary>
    /// The workbook's bytes as they are, or, when a print area or print titles is not a plain list of sheet ranges,
    /// a copy without those names. The file itself is never changed.
    /// </summary>
    public static byte[] WithoutUnreadable(byte[] content)
    {
        using (var input = new MemoryStream(content, writable: false))
        using (var document = SpreadsheetDocument.Open(input, false))
        {
            if (document.WorkbookPart?.Workbook?.DefinedNames is not { } names || !names.Elements<DefinedName>().Any(IsUnreadable))
                return content;
        }

        using var copy = new MemoryStream();
        copy.Write(content);
        using (var document = SpreadsheetDocument.Open(copy, true))
        {
            var workbook = document.WorkbookPart!.Workbook!;
            var names = workbook.DefinedNames!;
            foreach (var name in names.Elements<DefinedName>().Where(IsUnreadable).ToArray())
                name.Remove();
            // Excel refuses an empty definedNames element.
            if (!names.HasChildren)
                names.Remove();
            workbook.Save();
        }
        return copy.ToArray();
    }

    private static bool IsUnreadable(DefinedName name) =>
        PrintNames.Contains(name.Name?.Value) && !PlainAreas().IsMatch(name.Text ?? "");

    // Sheet!Range areas separated by commas: a cell, a range, whole columns or rows, or #REF! after a deleted range.
    // A sheet name with spaces or symbols is quoted, with its own quotes doubled.
    private const string Area =
        @"(?:'(?:[^']|'')+'|[^'!,()\s]+)!(?:\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?\d+:\$?\d+|#REF!)";

    [GeneratedRegex($@"^{Area}(?:,{Area})*\z", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
    private static partial Regex PlainAreas();
}
