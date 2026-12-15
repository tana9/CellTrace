using ClosedXML.Parser;

namespace CellTrace.Infrastructure.Excel;

internal enum FormulaNodeKind
{
    // A Literal's Text is a number or TRUE/FALSE as written, or a text value after a leading double quote.
    Expression, Literal, Reference, Name, StructuredColumn, Function, Unsupported,
    /// <summary>A comparison (= &lt;&gt; &lt; &gt; &lt;= &gt;=) or a text join (&amp;), the operator in Text: its operands can be shown as text.</summary>
    ComparisonOrJoin,
    /// <summary>A cell or range in another workbook, [1]Sheet!A1.</summary>
    ExternalReference,
    /// <summary>The same cell or range on a run of sheets (Sheet1:Sheet3!A1): Sheet is the first, Text the last.</summary>
    SheetSpanReference
}

/// <param name="Book">The link's number for anything in another workbook: 1 in [1]Sheet!A1 and in [1]!Name.</param>
internal sealed record FormulaNode(
    FormulaNodeKind Kind, string? Text = null, string? Sheet = null,
    ReferenceArea Area = default, IReadOnlyList<FormulaNode>? Children = null, SymbolRange Span = default,
    StructuredReferenceArea StructuredArea = default, string? FirstColumn = null, string? LastColumn = null,
    int? Book = null);

internal sealed class FormulaTreeFactory : IAstFactory<FormulaNode, FormulaNode, int>
{
    internal static readonly FormulaTreeFactory Instance = new();
    private static readonly FormulaNode Literal = new(FormulaNodeKind.Literal);
    private static readonly FormulaNode Empty = new(FormulaNodeKind.Expression);
    private static FormulaNode Unsupported(string reason, IReadOnlyList<FormulaNode>? args = null) =>
        new(FormulaNodeKind.Unsupported, reason, Children: args);
    /// <summary>Something in another workbook that is not a cell or range; Text says what it is.</summary>
    private static FormulaNode UnsupportedExternal(int book, string what, IReadOnlyList<FormulaNode>? args = null) =>
        new(FormulaNodeKind.Unsupported, what, Children: args, Book: book);
    private static FormulaNode FunctionNode(ReadOnlySpan<char> name, IReadOnlyList<FormulaNode> args, SymbolRange span) =>
        new(FormulaNodeKind.Function, name.ToString(), Children: args, Span: span);

    // Array elements need no text. The scalar literals below keep it so INDIRECT("Sheet!A1") can be read.
    public FormulaNode LogicalValue(int c, SymbolRange s, bool value) => Literal;
    public FormulaNode NumberValue(int c, SymbolRange s, double value) => Literal;
    public FormulaNode TextValue(int c, SymbolRange s, string value) => Literal;
    public FormulaNode ErrorValue(int c, SymbolRange s, ReadOnlySpan<char> value) => Empty;
    public FormulaNode BlankNode(int c, SymbolRange s) => Empty;
    public FormulaNode LogicalNode(int c, SymbolRange s, bool value) => new(FormulaNodeKind.Literal, value ? "TRUE" : "FALSE", Span: s);
    public FormulaNode ErrorNode(int c, SymbolRange s, ReadOnlySpan<char> value) =>
        value.Equals("#REF!", StringComparison.OrdinalIgnoreCase) ? Unsupported("無効なセル参照（#REF!）") : Empty;
    public FormulaNode NumberNode(int c, SymbolRange s, double value) =>
        new(FormulaNodeKind.Literal, value.ToString(System.Globalization.CultureInfo.InvariantCulture), Span: s);
    public FormulaNode TextNode(int c, SymbolRange s, string value) => new(FormulaNodeKind.Literal, "\"" + value, Span: s);
    public FormulaNode ArrayNode(int c, SymbolRange s, int rows, int columns, IReadOnlyList<FormulaNode> values) => Empty;

    public FormulaNode Reference(int c, SymbolRange s, ReferenceArea area) =>
        new(FormulaNodeKind.Reference, Area: area, Span: s);
    public FormulaNode SheetReference(int c, SymbolRange s, string sheet, ReferenceArea area) =>
        new(FormulaNodeKind.Reference, Sheet: sheet, Area: area, Span: s);
    public FormulaNode BangReference(int c, SymbolRange s, ReferenceArea area) => Unsupported("シートを特定できない参照");
    public FormulaNode Reference3D(int c, SymbolRange s, string first, string last, ReferenceArea area) =>
        new(FormulaNodeKind.SheetSpanReference, last, first, area, Span: s);
    public FormulaNode ExternalSheetReference(int c, SymbolRange s, int book, string sheet, ReferenceArea area) =>
        new(FormulaNodeKind.ExternalReference, Sheet: sheet, Area: area, Span: s, Book: book);
    public FormulaNode ExternalReference3D(int c, SymbolRange s, int book, string first, string last, ReferenceArea area) =>
        UnsupportedExternal(book, "複数シートの参照");

    public FormulaNode Name(int c, SymbolRange s, string name) => new(FormulaNodeKind.Name, name, Span: s);
    public FormulaNode SheetName(int c, SymbolRange s, string sheet, string name) => new(FormulaNodeKind.Name, name, sheet, Span: s);
    public FormulaNode BangName(int c, SymbolRange s, string name) => Unsupported("シートを特定できない名前");
    public FormulaNode ExternalName(int c, SymbolRange s, int book, string name) => UnsupportedExternal(book, "名前");
    public FormulaNode ExternalSheetName(int c, SymbolRange s, int book, string sheet, string name) =>
        UnsupportedExternal(book, "名前");

    public FormulaNode Function(int c, SymbolRange s, ReadOnlySpan<char> name, IReadOnlyList<FormulaNode> args) => FunctionNode(name, args, s);
    public FormulaNode Function(int c, SymbolRange s, string sheet, ReadOnlySpan<char> name, IReadOnlyList<FormulaNode> args) =>
        Unsupported("シート修飾付きの関数の参照は未確定", args);
    public FormulaNode ExternalFunction(int c, SymbolRange s, int book, string sheet, ReadOnlySpan<char> name, IReadOnlyList<FormulaNode> args) =>
        UnsupportedExternal(book, "関数", args);
    public FormulaNode ExternalFunction(int c, SymbolRange s, int book, ReadOnlySpan<char> name, IReadOnlyList<FormulaNode> args) =>
        UnsupportedExternal(book, "関数", args);
    // A function whose name also reads as a cell address (LOG10, ATAN2, DAYS360) arrives here. Excel never
    // calls a cell, so this is always that function.
    public FormulaNode CellFunction(int c, SymbolRange s, RowCol cell, IReadOnlyList<FormulaNode> args) =>
        FunctionNode(cell.GetDisplayStringA1().Replace("$", "", StringComparison.Ordinal), args, s);
    public FormulaNode StructureReference(int c, SymbolRange s, StructuredReferenceArea area, string? first, string? last) =>
        new(FormulaNodeKind.StructuredColumn, Span: s, StructuredArea: area, FirstColumn: first, LastColumn: last);
    public FormulaNode StructureReference(int c, SymbolRange s, string table, StructuredReferenceArea area, string? first, string? last) =>
        new(FormulaNodeKind.StructuredColumn, table, Span: s, StructuredArea: area, FirstColumn: first, LastColumn: last);
    public FormulaNode ExternalStructureReference(int c, SymbolRange s, int book, string table, StructuredReferenceArea area, string? first, string? last) =>
        UnsupportedExternal(book, "テーブル");

    public FormulaNode BinaryNode(int c, SymbolRange s, BinaryOperation op, FormulaNode left, FormulaNode right) =>
        op is BinaryOperation.Range or BinaryOperation.Intersection
            ? Unsupported("演算で決まるセル範囲は未確定")
            : new(op is BinaryOperation.Concat or BinaryOperation.Equal or BinaryOperation.NotEqual
                    or BinaryOperation.LessThan or BinaryOperation.GreaterThan
                    or BinaryOperation.LessOrEqualThan or BinaryOperation.GreaterOrEqualThan
                    ? FormulaNodeKind.ComparisonOrJoin
                    : FormulaNodeKind.Expression,
                // "&" marks a text join, so INDIRECT can rebuild an address joined from pieces; a comparison keeps its
                // operator, so an IF's condition can be tested against the saved values.
                op switch
                {
                    BinaryOperation.Concat => "&",
                    BinaryOperation.Equal => "=",
                    BinaryOperation.NotEqual => "<>",
                    BinaryOperation.LessThan => "<",
                    BinaryOperation.GreaterThan => ">",
                    BinaryOperation.LessOrEqualThan => "<=",
                    BinaryOperation.GreaterOrEqualThan => ">=",
                    _ => null
                },
                Children: [left, right], Span: s);
    public FormulaNode Unary(int c, SymbolRange s, UnaryOperation op, FormulaNode node) => op switch
    {
        UnaryOperation.SpillRange or UnaryOperation.ImplicitIntersection => Unsupported("動的なセル範囲は未確定"),
        // "-" marks a minus sign, so a lookup can read MATCH(x, A:A, -1).
        _ => new(FormulaNodeKind.Expression, op == UnaryOperation.Minus ? "-" : null, Children: [node], Span: s)
    };
    public FormulaNode Nested(int c, SymbolRange s, FormulaNode node) => node;
}
