using CellTrace.Domain.Workbooks;

namespace CellTrace.Application.Workbooks;

internal interface IFormulaReview
{
    FormulaReviewFinding[] Find(SheetSnapshot sheet);
}
