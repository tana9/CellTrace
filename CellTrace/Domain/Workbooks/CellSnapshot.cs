using System.Text.Json.Serialization;

namespace CellTrace.Domain.Workbooks;

/// <param name="FormulaShape">
/// Formulas on one sheet share this number when they read the same in R1C1 form, as a formula copied down
/// or across does. The formula list puts neighbouring cells with one shape on one row.
/// </param>
/// <param name="Style">The cell's entry in its sheet's <see cref="SheetSnapshot.CellStyles"/>; none for Excel's plain look.</param>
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
    int? FormulaShape = null,
    int? Style = null);

/// <summary>
/// The look a cell has in Excel: its fill and font colour as #RRGGBB, bold, italic, underline, strikethrough, the
/// font's size and the cell's borders. Each is left out when it looks as a plain cell does (no fill or white,
/// automatic or black text, plain text in the workbook's usual size, no borders), so plain cells need no entry.
/// </summary>
/// <param name="DiagonalUp">A line from the bottom-left corner to the top-right one.</param>
/// <param name="DiagonalDown">A line from the top-left corner to the bottom-right one.</param>
/// <param name="FontName">The font, when it is not the workbook's usual one.</param>
/// <param name="FontScale">The font's size as a share of the workbook's usual size, such as 1.5 for 16.5pt in an
/// 11pt workbook.</param>
internal sealed record CellStyleSnapshot(string? Fill = null, string? FontColor = null, bool? Bold = null,
    bool? Italic = null, bool? Underline = null, bool? Strikethrough = null, double? FontScale = null,
    CellBorderSnapshot? Top = null, CellBorderSnapshot? Right = null, CellBorderSnapshot? Bottom = null,
    CellBorderSnapshot? Left = null, CellBarSnapshot? Bar = null, CellBorderSnapshot? DiagonalUp = null,
    CellBorderSnapshot? DiagonalDown = null, string? FontName = null);

/// <summary>A conditional format's data bar: its length in percent of the cell's width, and its colour as #RRGGBB.</summary>
internal sealed record CellBarSnapshot(int Length, string Color);

/// <summary>One side of a cell's border, as the screen draws it.</summary>
/// <param name="Width">The line's width in pixels: 1 for thin, hair, dotted and dashed lines, 2 for medium ones,
/// 3 for thick and double lines.</param>
/// <param name="Line">solid, dashed, dotted or double.</param>
/// <param name="Color">The line's colour as #RRGGBB.</param>
internal sealed record CellBorderSnapshot(int Width, string Line, string Color);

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
