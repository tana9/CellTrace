using System.Text.Json.Serialization;

namespace CellTrace.Domain.Workbooks;

/// <summary>A cell a review flags, and why.</summary>
/// <param name="ExpectedFormula">The formula the review would expect there; empty when it has none to suggest.</param>
/// <param name="Above">For a formula pattern, the cell compared above; empty for other kinds.</param>
/// <param name="Below">For a formula pattern, the cell compared below; empty for other kinds.</param>
/// <param name="Cells">For a total, the cells it leaves out or counts twice.</param>
internal sealed record FormulaReviewFinding(
    string Address, FormulaReviewKind Kind, string ExpectedFormula, string Above, string Below,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string[]? Cells = null);

// The JSON names are part of the viewer contract (workbook-types.d.ts), so they are fixed here
// instead of depending on each serializer's naming policy.
[JsonConverter(typeof(JsonStringEnumConverter<FormulaReviewKind>))]
internal enum FormulaReviewKind
{
    [JsonStringEnumMemberName("formulaMismatch")] FormulaMismatch,
    [JsonStringEnumMemberName("manualNumber")] ManualNumber,
    /// <summary>A SUM of a range with numbers right after it, or before the total, that it leaves out.</summary>
    [JsonStringEnumMemberName("sumRangeGap")] SumRangeGap,
    /// <summary>A SUM whose range holds a subtotal of cells it already adds up.</summary>
    [JsonStringEnumMemberName("sumIncludesSubtotal")] SumIncludesSubtotal
}
