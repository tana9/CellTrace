using System.Text.Encodings.Web;
using System.Text.Json;
using System.Text.Json.Serialization;
using System.Text.Unicode;
using CellTrace.Domain.Workbooks;

namespace CellTrace.Application.Viewer;

// What C# and the viewer (Presentation/WebSource, and the HTML report built from it) exchange.
// tools/CellTrace.TypeGen turns these types into TypeScript declarations.

internal sealed record WorkbookTransferHeader(WorkbookSnapshot Workbook, int[] CellCounts);
internal sealed record InteractiveReportPayload(WorkbookSnapshot Workbook, bool IncludeReview,
    ReportStartCell? StartCell = null);

/// <summary>A cell by its sheet and address, as A1: where an exported report opens.</summary>
internal sealed record ReportStartCell(string Sheet, string Address);
internal sealed record FormulaReviewResponse(string Name, FormulaReviewFinding[] Findings);

internal static class ViewerCommands
{
    public const string FormulaReview = "celltrace:formula-review";
    public const string InvalidDrop = "celltrace:invalid-drop";
    public const string WorkbookDrop = "celltrace:workbook-drop";
    public const string Help = "celltrace:help";
}

internal static class WorkbookWireJson
{
    // Preserve non-ASCII text, but escape HTML-sensitive characters: JSON is embedded in scripts and HTML.
    internal static readonly JsonSerializerOptions Options = new(JsonSerializerDefaults.Web)
    {
        Encoder = JavaScriptEncoder.Create(UnicodeRanges.All),
        DefaultIgnoreCondition = JsonIgnoreCondition.WhenWritingNull
    };
}
