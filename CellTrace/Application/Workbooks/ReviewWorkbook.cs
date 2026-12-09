using CellTrace.Domain.Workbooks;

namespace CellTrace.Application.Workbooks;

internal sealed class ReviewWorkbook(IFormulaReview review)
{
    internal WorkbookSnapshot Execute(WorkbookSnapshot workbook) =>
        workbook with { Sheets = workbook.Sheets.Select(ReviewSheet).ToArray() };

    private SheetSnapshot ReviewSheet(SheetSnapshot sheet)
    {
        var findings = review.Find(sheet);
        return sheet with { ReviewFindings = findings.Length > 0 ? findings : null };
    }
}
