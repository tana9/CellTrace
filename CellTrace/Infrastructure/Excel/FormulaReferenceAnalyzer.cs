using CellTrace.Domain.Workbooks;
using ClosedXML.Parser;

namespace CellTrace.Infrastructure.Excel;

/// <summary>
/// Walks a formula's tree and collects the cells it refers to, the parts the viewer can replace or link, and
/// what could not be resolved. Resolving each kind of reference is left to the classes it calls.
/// </summary>
internal sealed class FormulaReferenceAnalyzer
{
    private const string ParseWarning = "数式を解析できませんでした";
    private const string ConditionalAdvisory = "分岐によっては使われない参照を含みます";
    private const string ExternalReason = "外部ブックの値は、このブックに保存されたものです（外部のファイルは開いていません）";

    private readonly SheetAreas _areas;
    private readonly DefinedNameResolver _names;
    private readonly StructuredTableReferenceResolver _tableResolver;
    private readonly IReadOnlyDictionary<int, ExternalWorkbookLink> _externalBooks;

    public FormulaReferenceAnalyzer(IEnumerable<string> sheetNames, IEnumerable<NameSnapshot> definedNames,
        IEnumerable<(string Sheet, TableSnapshot Table)>? tables = null,
        IReadOnlyDictionary<int, ExternalWorkbookLink>? externalBooks = null)
    {
        _areas = new SheetAreas(sheetNames);
        _names = new DefinedNameResolver(definedNames, _areas);
        _tableResolver = new StructuredTableReferenceResolver(tables ?? []);
        _externalBooks = externalBooks ?? new Dictionary<int, ExternalWorkbookLink>();
    }

    public FormulaAnalysis Analyze(string formula, string sheet, string? formulaAddress = null)
    {
        var root = FormulaTree.Parse(formula, out var offset);
        if (root is null)
        {
            return new([], [ParseWarning], UnresolvedReferences: [ParseWarning]);
        }

        var source = new Source(formula, offset, sheet, formulaAddress);
        var lookups = FormulaLookups.Collect(root, node => ResolveAlone(source, node));
        return ToAnalysis(source, root, Walk(source, root), node => ResolveAlone(source, node)) with { Lookups = lookups };
    }

    /// <summary>Visits every node in formula order and collects what each one refers to.</summary>
    private Findings Walk(Source source, FormulaNode root)
    {
        var found = new Findings();
        var stack = new Stack<(FormulaNode Node, bool CanSubstitute, bool AcceptsText, IfPartBuilder? Part)>();
        // "=A1" on its own shows A1's value whatever its type.
        stack.Push((root, true, true, null));
        while (stack.TryPop(out var entry))
        {
            var (node, canSubstitute, acceptsText, part) = entry;
            var oldCount = found.References.Count;
            var oldOperands = found.Operands.Count;
            var oldExternals = found.Externals.Count;
            node = Resolve(source, node, ref canSubstitute, acceptsText, found);
            if (found.References.Count == oldCount + 1)
                AddOperand(source, node, canSubstitute, acceptsText, found);
            if (found.Externals.Count > oldExternals && FormulaOperands.External(source.Formula, source.Offset, node.Span,
                    found.Externals[^1], canSubstitute, acceptsText) is { } external)
                found.Operands.Add(external);
            if (part is null)
                found.OutsideIfs.AddRange(found.References.Skip(oldCount));
            else
                part.Add(found, oldCount, oldOperands);
            if (node.Children is { } children)
            {
                var childrenAcceptText = ChildrenAcceptText(node);
                var conditional = StartIf(source, node, ReferenceEquals(node, root), part, found);
                for (var i = children.Count - 1; i >= 0; i--)
                    stack.Push((children[i], canSubstitute, childrenAcceptText, conditional?.Parts[i] ?? part));
            }
        }
        return found;
    }

    /// <summary>An IF with a condition and one or two branches starts its own parts, inside the part it is in.</summary>
    private static IfBuilder? StartIf(Source source, FormulaNode node, bool whole, IfPartBuilder? part, Findings found)
    {
        if (node.Kind != FormulaNodeKind.Function
            || !string.Equals(ExcelFunctions.ShortName(node.Text!), "IF", StringComparison.OrdinalIgnoreCase)
            || node.Children is not { Count: 2 or 3 })
            return null;
        var conditional = new IfBuilder(source.Offset, node, part, found.Ifs.Count, whole);
        found.Ifs.Add(conditional);
        return conditional;
    }

    /// <summary>The analysis the viewer receives: distinct references, warnings and operands.</summary>
    private static FormulaAnalysis ToAnalysis(Source source, FormulaNode root, Findings found,
        Func<FormulaNode, FormulaReference?> resolve)
    {
        var references = found.References;
        var warnings = found.Warnings;
        var isStaticSum = IsStaticSum(source, root, references, warnings);
        var unresolved = warnings.Count == 0 ? null : warnings.ToArray();
        if (found.Conditional)
            warnings.Add(ConditionalAdvisory);
        return new([.. references.Distinct()], [.. warnings], found.Operands.Count == 0 ? null : [.. found.Operands],
            isStaticSum, unresolved, found.Ifs.Count == 0 ? null : [.. found.Ifs.Select(i => i.Build(resolve))],
            Externals: found.Externals.Count == 0 ? null : [.. found.Externals.Distinct()],
            RefsOutsideIfs: found.Ifs.Count == 0 ? null : [.. found.OutsideIfs.Distinct()],
            ExternalBooks: found.Books.Count == 0 ? null : [.. found.Books]);
    }

    /// <summary>
    /// Adds what one node refers to, and narrows <paramref name="canSubstitute"/> for the node and its children.
    /// Returns the node as resolved: a table's [@Column] shorthand is read from the formula text.
    /// </summary>
    private FormulaNode Resolve(Source source, FormulaNode node, ref bool canSubstitute, bool acceptsText, Findings found)
    {
        if (node.Book is { } book)
            found.Books.Add(book);
        switch (node.Kind)
        {
            case FormulaNodeKind.Reference:
                _areas.Add(node.Sheet ?? source.Sheet, node.Area, null, found.References, found.Warnings);
                break;
            case FormulaNodeKind.Name when _names.External(node.Text!, node.Sheet ?? source.Sheet) is { } named:
                found.Books.Add(named.Node.Book!.Value);
                AddExternal(named.Node, named.Alias, found);
                break;
            case FormulaNodeKind.Name:
                _names.Add(node.Text!, node.Sheet ?? source.Sheet, found.References, found.Warnings);
                foreach (var number in _names.ExternalBooks(node.Text!, node.Sheet ?? source.Sheet))
                {
                    found.Books.Add(number);
                    found.Warnings.Add($"外部ブック「{BookName(number)}」を参照する名前は未対応");
                }
                break;
            case FormulaNodeKind.StructuredColumn:
                node = ResolveTable(source, node, found);
                // Only same-row single-cell references can be shown as scalar values.
                canSubstitute &= node.StructuredArea == StructuredReferenceArea.ThisRow;
                break;
            case FormulaNodeKind.Function:
                ResolveFunction(source, node, canSubstitute, acceptsText, found);
                canSubstitute &= ExcelFunctions.UsesOnlyValues(ExcelFunctions.ShortName(node.Text!));
                break;
            case FormulaNodeKind.Unsupported:
                found.Warnings.Add(node.Book is { } other ? $"外部ブック「{BookName(other)}」の{node.Text}は未対応" : node.Text!);
                canSubstitute = false;
                break;
            case FormulaNodeKind.SheetSpanReference:
                _areas.AddSpan(node.Sheet!, node.Text!, node.Area, found.References, found.Warnings);
                break;
            case FormulaNodeKind.ExternalReference:
                AddExternal(node, null, found);
                break;
        }
        return node;
    }

    private void AddExternal(FormulaNode node, string? alias, Findings found)
    {
        if (External(node, alias) is { } external)
        {
            found.Externals.Add(external);
            found.Warnings.Add(ExternalReason);
        }
        else
            found.Warnings.Add("範囲を解決できない参照");
    }

    /// <summary>Another workbook's cell or range, named by its file, with the value this workbook kept for it.</summary>
    private ExternalCellReference? External(FormulaNode node, string? alias)
    {
        if (SheetAreas.Bounds(node.Area) is not { } area)
            return null;
        var number = node.Book!.Value;
        var link = _externalBooks.GetValueOrDefault(number);
        // A range's values are sent once with the workbook, not with every formula that refers to it.
        var value = area.R1 == area.R2 && area.C1 == area.C2 ? link?.Value(node.Sheet!, area.Label) : null;
        return new(BookName(number), node.Sheet!, area.Label, number,
            area.R1, area.R2, area.C1, area.C2, value?.Text, value?.Type, alias);
    }

    /// <summary>The linked file's name, or its number as written when the workbook does not say it.</summary>
    private string BookName(int number) => _externalBooks.GetValueOrDefault(number)?.FileName ?? "[" + number + "]";

    /// <summary>
    /// The one reference a cell, range, name or table reference stands for; null if it cannot be resolved. For
    /// another workbook's cell, the value kept for it as a constant.
    /// </summary>
    private FormulaReference? ResolveAlone(Source source, FormulaNode node)
    {
        var found = new Findings();
        var canSubstitute = false;
        Resolve(source, node, ref canSubstitute, false, found);
        if (found.Externals is [var external])
            return KeptConstant(external) is { } kept ? new(Literal: kept) : null;
        return found.Warnings.Count == 0 && found.References is [var reference] ? reference : null;
    }

    /// <summary>The kept value as a constant is written in a formula; null for an error or no value.</summary>
    private static string? KeptConstant(ExternalCellReference cell) => cell.ValueType switch
    {
        CellValueType.Number => cell.Value,
        CellValueType.Text => "\"" + cell.Value?.Replace("\"", "\"\"", StringComparison.Ordinal) + "\"",
        CellValueType.Boolean => cell.Value?.ToUpperInvariant(),
        _ => null
    };

    /// <summary>Adds the cells a table reference covers, or why they cannot be found; returns the node as read.</summary>
    private FormulaNode ResolveTable(Source source, FormulaNode node, Findings found)
    {
        node = ThisRowShorthand.Normalize(source.Formula, source.Offset, node);
        if (_tableResolver.Resolve(node, source.Sheet, source.Address, out var tableSheet, out var tableArea) is { } issue)
            found.Warnings.Add(issue);
        else
            _areas.Add(tableSheet, tableArea, TableLabel(source, node), found.References, found.Warnings);
        return node;
    }

    /// <summary>Adds the saved targets of an INDIRECT call and the warnings a function's kind calls for.</summary>
    private void ResolveFunction(Source source, FormulaNode node, bool canSubstitute, bool acceptsText, Findings found)
    {
        if (FormulaOperands.Indirect(source.Formula, source.Offset, node, source.Sheet, acceptsText, _areas) is { } indirect)
            found.Operands.Add(indirect with { LinkOnly = !canSubstitute });
        found.Conditional |= CheckFunction(node.Text!, found.Warnings);
    }

    /// <summary>The table reference as written, such as SalesDetails[小計], to label the range it resolved to.</summary>
    private static string TableLabel(Source source, FormulaNode node)
    {
        var start = source.Offset + node.Span.Start;
        var end = start + node.Span.Length;
        return start >= 0 && end > start && end <= source.Formula.Length
            ? source.Formula[start..end]
            : $"{node.Text}[{node.FirstColumn}]";
    }

    /// <summary>
    /// For the reference just resolved: where a value can stand in, show it; anywhere else (a range, VLOOKUP's
    /// table, ROW's argument) keep the reference as written but still link it to its cell.
    /// </summary>
    private static void AddOperand(Source source, FormulaNode node, bool canSubstitute, bool acceptsText, Findings found)
    {
        var reference = found.References[^1];
        var operand = canSubstitute
            ? FormulaOperands.Substitute(source.Formula, source.Offset, node.Span, reference, acceptsText)
            : null;
        operand ??= node.Kind switch
        {
            FormulaNodeKind.Reference => FormulaOperands.ReferenceLink(source.Formula, source.Offset, node.Span, reference),
            FormulaNodeKind.Name or FormulaNodeKind.StructuredColumn =>
                FormulaOperands.NamedLink(source.Formula, source.Offset, node.Span, reference),
            _ => null
        };
        if (operand is not null)
            found.Operands.Add(operand);
    }

    /// <summary>
    /// Text is meaningful only directly under a comparison, a join or a conditional function;
    /// inside SUM or arithmetic a text value would change what the formula means.
    /// </summary>
    private static bool ChildrenAcceptText(FormulaNode node) =>
        node.Kind == FormulaNodeKind.ComparisonOrJoin
        || (node.Kind == FormulaNodeKind.Function
            && ExcelFunctions.ShortName(node.Text!) is var name
            && (ExcelFunctions.IsConditional(name) || ExcelFunctions.ReadsArgumentsAsText(name)));

    /// <summary>A SUM of fixed, fully resolved cells, ranges, names or whole table columns and nothing else.</summary>
    private static bool IsStaticSum(Source source, FormulaNode root, List<FormulaReference> references,
        HashSet<string> warnings) =>
        root.Kind == FormulaNodeKind.Function
        && string.Equals(root.Text, "SUM", StringComparison.OrdinalIgnoreCase)
        && root.Children is { Count: > 0 } arguments
        && arguments.All(arg => arg.Kind is FormulaNodeKind.Reference or FormulaNodeKind.Name
            || (arg.Kind == FormulaNodeKind.StructuredColumn
                && ThisRowShorthand.Normalize(source.Formula, source.Offset, arg).StructuredArea
                    is StructuredReferenceArea.None or StructuredReferenceArea.Data))
        && warnings.Count == 0
        && references.Count == arguments.Count
        && references.All(reference => reference.Sheet is not null && reference.Literal is null);

    /// <summary>Warns about a function whose references are decided at calculation time; returns whether it branches.</summary>
    private static bool CheckFunction(string name, HashSet<string> warnings)
    {
        var shortName = ExcelFunctions.ShortName(name);
        if (ExcelFunctions.IsDynamic(shortName))
            warnings.Add($"{shortName.ToUpperInvariant()}: 動的に決まる参照は未確定");
        return ExcelFunctions.IsConditional(shortName);
    }

    /// <summary>The formula being analyzed: its text, where the parsed part starts, and the cell it is in.</summary>
    private readonly record struct Source(string Formula, int Offset, string Sheet, string? Address);

    /// <summary>What the walk has collected so far.</summary>
    private sealed class Findings
    {
        public List<FormulaReference> References { get; } = [];
        public HashSet<string> Warnings { get; } = [with(StringComparer.Ordinal)];
        public List<FormulaOperand> Operands { get; } = [];
        public List<IfBuilder> Ifs { get; } = [];
        /// <summary>References written outside every IF, once for each time.</summary>
        public List<FormulaReference> OutsideIfs { get; } = [];
        public List<ExternalCellReference> Externals { get; } = [];
        public SortedSet<int> Books { get; } = [];
        public bool Conditional { get; set; }
    }

    /// <summary>One argument of an IF (0 the condition, 1 true, 2 false) and what it refers to.</summary>
    private sealed class IfPartBuilder(int offset, FormulaNode? node, IfPartBuilder? parent, int ifIndex, int index)
    {
        public IfPartBuilder? Parent { get; } = parent;
        public FormulaNode? Node => node;
        public int IfIndex => ifIndex;
        public int Index => index;
        public List<FormulaReference> References { get; } = [];
        public List<FormulaOperand> Operands { get; } = [];
        private readonly List<FormulaReference> _own = [];

        /// <summary>Adds what one node found to this part and to every part it is inside.</summary>
        public void Add(Findings found, int fromReference, int fromOperand)
        {
            _own.AddRange(found.References.Skip(fromReference));
            for (var current = this; current is not null; current = current.Parent)
            {
                current.References.AddRange(found.References.Skip(fromReference));
                current.Operands.AddRange(found.Operands.Skip(fromOperand));
            }
        }

        public IfPart Build()
        {
            FormulaReference[] all = [.. References.Distinct()], own = [.. _own.Distinct()];
            return new(node is null || node.Span.Length == 0 ? 0 : offset + node.Span.Start, node?.Span.Length ?? 0,
                all, [.. Operands], own.Length == all.Length ? null : own);
        }
    }

    private sealed class IfBuilder
    {
        private readonly int _offset;
        private readonly FormulaNode _node;
        public IfPartBuilder[] Parts { get; }

        private readonly bool _whole;
        private readonly IfPartBuilder? _within;

        /// <param name="parent">The IF part this IF is inside, if any.</param>
        /// <param name="index">This IF's position in the formula's list of IFs.</param>
        /// <param name="whole">This IF is the whole formula.</param>
        public IfBuilder(int offset, FormulaNode node, IfPartBuilder? parent, int index, bool whole)
        {
            _offset = offset;
            _node = node;
            _whole = whole;
            // Directly one branch of another IF, not inside a calculation there.
            _within = parent is { Index: 1 or 2 } && ReferenceEquals(parent.Node, node) ? parent : null;
            Parts = Enumerable.Range(0, 3)
                .Select(i => new IfPartBuilder(offset, i < node.Children!.Count ? node.Children[i] : null, parent, index, i))
                .ToArray();
        }

        public IfAnalysis Build(Func<FormulaNode, FormulaReference?> resolve)
        {
            var children = _node.Children!;
            return new(_offset + _node.Span.Start, _node.Span.Length, Parts[0].Build(), Parts[1].Build(),
                Parts[2].Build(), IfConditions.Describe(children[0], resolve),
                _whole, _within?.IfIndex, _within is null ? null : _within.Index == 1,
                IfConditions.Value(children[1], resolve),
                children.Count == 3 ? IfConditions.Value(children[2], resolve) : new LookupArgument(Literal: "FALSE"));
        }
    }
}
