using CellTrace.Application.Workbooks;
using CellTrace.Domain.Workbooks;

namespace CellTrace.Infrastructure.Excel;

internal sealed class LocalFormulaReview : IFormulaReview
{
    public FormulaReviewFinding[] Find(SheetSnapshot sheet) =>
        FormulaPatternReview.Find(sheet.Name, sheet.Cells);
}
