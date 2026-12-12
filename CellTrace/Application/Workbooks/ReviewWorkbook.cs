using CellTrace.Domain.Workbooks;

namespace CellTrace.Application.Workbooks;

/// <summary>
/// Flags the cells worth a second look: each sheet's own checks, and the loops of references across the workbook.
/// A cell in a loop shows the loop, since that keeps its result from being trusted at all.
/// </summary>
internal sealed class ReviewWorkbook(IFormulaReview review)
{
    internal WorkbookSnapshot Execute(WorkbookSnapshot workbook)
    {
        var loops = CircularReferenceReview.Find(workbook);
        return workbook with { Sheets = [.. workbook.Sheets.Select(sheet => ReviewSheet(sheet, loops.GetValueOrDefault(sheet.Name) ?? []))] };
    }

    private SheetSnapshot ReviewSheet(SheetSnapshot sheet, FormulaReviewFinding[] loops)
    {
        FormulaReviewFinding[] findings = [.. loops.Concat(review.Find(sheet)).DistinctBy(finding => finding.Address)];
        return sheet with { ReviewFindings = findings.Length > 0 ? findings : null };
    }
}
