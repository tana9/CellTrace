using System.Text.Json.Serialization;

namespace CellTrace.Domain.Workbooks;

/// <param name="ExternalBooks">
/// The numbers of the other workbooks the formula uses in any way, also through a name or a table whose cells are not found.
/// </param>
internal sealed record FormulaAnalysis(
    FormulaReference[] Refs, string[] Warnings, FormulaOperand[]? Operands = null, bool HasStaticSumRanges = false,
    string[]? UnresolvedReferences = null, IfAnalysis[]? Ifs = null, LookupCall[]? Lookups = null,
    ExternalCellReference[]? Externals = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] FormulaReference[]? RefsOutsideIfs = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] int[]? ExternalBooks = null);

/// <param name="Test">The condition in a form the viewer can test against saved values, when it is one.</param>
/// <param name="Whole">The IF is the whole formula, so its result is the cell's saved value.</param>
/// <param name="Parent">
/// For an IF that is itself one branch of another (=IF(a,IF(b,x,y),z)), that IF's position in the list. Its result
/// is the cell's value when the outer one took that branch.
/// </param>
/// <param name="InTrueBranch">For an IF with a parent: whether it is the parent's true branch.</param>
/// <param name="TrueValue">The true branch when it is one value (a constant, a cell or a lookup call).</param>
/// <param name="FalseValue">The false branch when it is one value; FALSE when the IF has no false branch.</param>
internal sealed record IfAnalysis(int Start, int Length, IfPart Condition, IfPart WhenTrue, IfPart WhenFalse,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] IfTest? Test = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool Whole = false,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] int? Parent = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] bool? InTrueBranch = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] LookupArgument? TrueValue = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] LookupArgument? FalseValue = null);

/// <summary>
/// A condition the viewer can test against the saved values, without calculating the workbook.
/// </summary>
/// <param name="Op">
/// = &lt;&gt; &lt; &gt; &lt;= &gt;= compare the two values; AND, OR and NOT combine the tests; ISBLANK, ISNUMBER and ISTEXT
/// test the one value; VALUE uses the one value as TRUE/FALSE, as Excel does (0 and an empty cell are FALSE).
/// </param>
/// <param name="Values">The values compared or tested: constants, single cells or lookup calls.</param>
/// <param name="Tests">The tests AND, OR and NOT combine.</param>
internal sealed record IfTest(string Op,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] LookupArgument[]? Values = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] IfTest[]? Tests = null);

/// <param name="Refs">Every reference in the part, those of IFs inside it included.</param>
/// <param name="OwnRefs">
/// The references written in the part itself, not inside another IF there; absent when they are all of Refs.
/// </param>
internal sealed record IfPart(int Start, int Length, FormulaReference[] Refs, FormulaOperand[] Operands,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] FormulaReference[]? OwnRefs = null);

/// <param name="AcceptsText">
/// The operand sits where Excel compares or joins values (a comparison, &amp;, or an IF-style argument),
/// so the viewer may show a text or TRUE/FALSE value there. Elsewhere only numbers are shown.
/// </param>
/// <param name="LinkOnly">A cell or range kept as written and only linked: to the cell, or a range's top-left cell.</param>
/// <param name="Range">For a linked range: its bounds such as A4:E7, marked when the link is followed.</param>
/// <param name="Indirect">For a whole INDIRECT(...) call: the pieces of its A1-style address.</param>
/// <param name="External">For another workbook's cell or range: what it refers to, to name its file and show its value.</param>
internal sealed record FormulaOperand(
    int Start, int Length, string? Sheet, string? Address, string? Literal,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool AcceptsText = false,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool LinkOnly = false,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] IReadOnlyList<IndirectPart>? Indirect = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? Range = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] ExternalCellReference? External = null);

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

/// <summary>
/// A lookup or reference function call (VLOOKUP, MATCH, INDEX, OFFSET, ...) and what each of its arguments is, so the viewer can work out
/// from the saved values which cells it used. Calls inside another one appear as that call's arguments.
/// </summary>
/// <param name="Function">The function's name in capitals, without the file's prefixes.</param>
/// <param name="Whole">The call is the whole formula, so its result is the cell's saved value.</param>
internal sealed record LookupCall(
    string Function, LookupArgument[] Arguments,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingDefault)] bool Whole = false);

/// <summary>
/// One argument: a constant as written (a number, TRUE/FALSE, or text after a leading double quote), a cell or
/// range, or another lookup call. None of them when the argument is something else, such as a calculation.
/// </summary>
internal sealed record LookupArgument(
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? Literal = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] FormulaReference? Reference = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] LookupCall? Call = null);

/// <summary>
/// A cell or range in another workbook: the file's name, the sheet and the address, with the value this workbook kept
/// for a single cell when it was saved. The other file is not opened, so its formulas cannot be followed.
/// </summary>
/// <param name="Book">The file's name, or the number as written, such as [1], when the workbook does not say it.</param>
/// <param name="Number">The link's number in the formula; a range's values are in the workbook's external book of that number.</param>
/// <param name="Alias">The defined name of this workbook the formula uses for it, when it is not written directly.</param>
internal sealed record ExternalCellReference(
    string Book, string Sheet, string Address, int Number, int R1, int R2, int C1, int C2,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? Value = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] CellValueType? ValueType = null,
    [property: JsonIgnore(Condition = JsonIgnoreCondition.WhenWritingNull)] string? Alias = null);
