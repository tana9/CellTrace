using CellTrace.Domain.Workbooks;

namespace CellTrace.Application.Workbooks;

/// <summary>
/// Runs several reviews over a sheet as one. A cell flagged by more than one keeps the finding of the review listed
/// first, since the viewer shows one finding per cell.
/// </summary>
internal sealed class CombinedFormulaReview(params IFormulaReview[] reviews) : IFormulaReview
{
    public FormulaReviewFinding[] Find(SheetSnapshot sheet) =>
        [.. reviews.SelectMany(review => review.Find(sheet)).DistinctBy(finding => finding.Address)];
}
