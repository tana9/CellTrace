using System.Text.Json.Serialization;

namespace CellTrace.Domain.Workbooks;

internal sealed record FormulaReviewFinding(
    string Address, FormulaReviewKind Kind, string ExpectedFormula, string Above, string Below);

// The JSON names are part of the viewer contract (workbook-types.d.ts), so they are fixed here
// instead of depending on each serializer's naming policy.
[JsonConverter(typeof(JsonStringEnumConverter<FormulaReviewKind>))]
internal enum FormulaReviewKind
{
    [JsonStringEnumMemberName("formulaMismatch")] FormulaMismatch,
    [JsonStringEnumMemberName("manualNumber")] ManualNumber
}
