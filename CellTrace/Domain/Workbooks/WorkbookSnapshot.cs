using System.Text.Json.Serialization;

namespace CellTrace.Domain.Workbooks;

internal sealed record WorkbookSnapshot(string FileName, SheetSnapshot[] Sheets, NameSnapshot[] Names);

internal sealed record SheetSnapshot(
    string Name, CellSnapshot[] Cells, string[] MergedRanges, FormulaReviewFinding[]? ReviewFindings = null, bool IsHidden = false,
    TableSnapshot[]? Tables = null);

internal sealed record TableSnapshot(string Name, TableColumnSnapshot[] Columns,
    int FirstRow, int LastRow, int FirstColumn, bool HasHeader, bool HasTotals);
internal sealed record TableColumnSnapshot(string Name, string? Address);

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
    CellAnnotation[]? Annotations = null);

/// <summary>The type of the value shown: the input, or the cached result of a formula.</summary>
[JsonConverter(typeof(JsonStringEnumConverter<CellValueType>))]
internal enum CellValueType { Blank, Boolean, Number, Text, Error, DateTime, TimeSpan }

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

internal sealed record CellAnnotation(AnnotationKind Kind, string? Author, string Text, bool IsReply = false);

[JsonConverter(typeof(JsonStringEnumConverter<AnnotationKind>))]
internal enum AnnotationKind
{
    /// <summary>A legacy note.</summary>
    [JsonStringEnumMemberName("note")] Note,
    /// <summary>A threaded comment or reply.</summary>
    [JsonStringEnumMemberName("comment")] Comment
}

internal sealed record NameSnapshot(string Name, string? SheetScope, string RefersTo);

internal sealed record FormulaAnalysis(
    FormulaReference[] Refs, string[] Warnings, FormulaOperand[]? Operands = null, bool HasStaticSumRanges = false,
    string[]? UnresolvedReferences = null);

/// <param name="AcceptsText">
/// The operand sits where Excel compares or joins values (a comparison, &amp;, or an IF-style argument),
/// so the viewer may show a text or TRUE/FALSE value there. Elsewhere only numbers are shown.
/// </param>
/// <param name="LinkOnly">A cell or range kept as written and only linked: to the cell, or a range's top-left cell.</param>
/// <param name="Range">For a linked range: its bounds such as A4:E7, marked when the link is followed.</param>
/// <param name="Indirect">For a whole INDIRECT(...) call: the pieces of its A1-style address.</param>
internal sealed record FormulaOperand(
    int Start, int Length, string? Sheet, string? Address, string? Literal,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool AcceptsText = false,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool LinkOnly = false,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] IReadOnlyList<IndirectPart>? Indirect = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? Range = null);

/// <summary>
/// One piece of an INDIRECT address joined with &amp;: fixed text, or a cell whose saved value is used.
/// The viewer joins the pieces from saved values to find the cell INDIRECT pointed at when the file was saved.
/// </summary>
internal sealed record IndirectPart(
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? Text = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? Sheet = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? Address = null);

internal sealed record FormulaReference(
    string? Sheet = null, string? Addr = null,
    int R1 = 0, int R2 = 0, int C1 = 0, int C2 = 0,
    string? Alias = null, string? Literal = null);
