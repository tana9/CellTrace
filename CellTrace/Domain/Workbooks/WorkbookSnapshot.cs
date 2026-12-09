namespace CellTrace.Domain.Workbooks;

internal sealed record WorkbookSnapshot(string FileName, SheetSnapshot[] Sheets, NameSnapshot[] Names);

internal sealed record SheetSnapshot(
    string Name, CellSnapshot[] Cells, string[] MergedRanges, FormulaReviewFinding[]? ReviewFindings = null, bool IsHidden = false,
    TableSnapshot[]? Tables = null);

internal sealed record TableSnapshot(string Name, TableColumnSnapshot[] Columns,
    int FirstRow, int LastRow, int FirstColumn, bool HasHeader, bool HasTotals);
internal sealed record TableColumnSnapshot(string Name, string? Address);

internal sealed record FormulaReviewFinding(
    string Address, string Kind, string ExpectedFormula, string Above, string Below);

internal sealed record CellSnapshot(
    string Address,
    string? Formula,
    string? Value,
    string ValueType,
    string ValueState,
    string NumberFormat,
    int NumberFormatId,
    string? FormattedValue = null,
    FormulaAnalysis? Analysis = null,
    CellAnnotation[]? Annotations = null);

internal sealed record CellAnnotation(string Kind, string? Author, string Text, bool IsReply = false);

internal sealed record NameSnapshot(string Name, string? SheetScope, string RefersTo);

internal sealed record FormulaAnalysis(
    FormulaReference[] Refs, string[] Warnings, FormulaOperand[]? Operands = null, bool HasStaticSumRanges = false,
    string[]? UnresolvedReferences = null);

internal sealed record FormulaOperand(
    int Start, int Length, string? Sheet, string? Address, string? Literal);

internal sealed record FormulaReference(
    string? Sheet = null, string? Addr = null,
    int R1 = 0, int R2 = 0, int C1 = 0, int C2 = 0,
    string? Alias = null, string? Literal = null);