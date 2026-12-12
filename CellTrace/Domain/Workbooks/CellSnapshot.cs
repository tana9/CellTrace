using System.Text.Json.Serialization;

namespace CellTrace.Domain.Workbooks;

/// <param name="FormulaShape">
/// Formulas on one sheet share this number when they read the same in R1C1 form, as a formula copied down
/// or across does. The formula list puts neighbouring cells with one shape on one row.
/// </param>
internal sealed record CellSnapshot(
    string Address,
    string? Formula,
    string? Value,
    CellValueType ValueType,
    CellValueState ValueState,
    string NumberFormat,
    int NumberFormatId,
    string? FormattedValue = null,
    FormulaAnalysis? Analysis = null,
    CellAnnotation[]? Annotations = null,
    int? FormulaShape = null);

/// <summary>The type of the value shown: the input, or the cached result of a formula.</summary>
[JsonConverter(typeof(JsonStringEnumConverter<CellValueType>))]
internal enum CellValueType { Blank, Boolean, Number, Text, Error, DateTime, TimeSpan }

// The JSON names are part of the viewer contract (workbook-types.d.ts), so they are fixed here
// instead of depending on each serializer's naming policy.
[JsonConverter(typeof(JsonStringEnumConverter<CellValueState>))]
internal enum CellValueState
{
    /// <summary>A typed value, not a formula.</summary>
    [JsonStringEnumMemberName("input")] Input,
    /// <summary>A formula whose last result was saved in the file. CellTrace never recalculates it.</summary>
    [JsonStringEnumMemberName("cached")] Cached,
    /// <summary>A formula saved without its result.</summary>
    [JsonStringEnumMemberName("missingCache")] MissingCache,
    /// <summary>An empty cell kept only for its note or comment.</summary>
    [JsonStringEnumMemberName("blank")] Blank
}
