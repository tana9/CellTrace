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

    private readonly SheetAreas _areas;
    private readonly DefinedNameResolver _names;
    private readonly StructuredTableReferenceResolver _tableResolver;

    public FormulaReferenceAnalyzer(IEnumerable<string> sheetNames, IEnumerable<NameSnapshot> definedNames,
        IEnumerable<(string Sheet, TableSnapshot Table)>? tables = null)
    {
        _areas = new SheetAreas(sheetNames);
        _names = new DefinedNameResolver(definedNames, _areas);
        _tableResolver = new StructuredTableReferenceResolver(tables ?? []);
    }

    public FormulaAnalysis Analyze(string formula, string sheet, string? formulaAddress = null)
    {
        var root = FormulaTree.Parse(formula, out var offset);
        if (root is null)
        {
            return new([], [ParseWarning], UnresolvedReferences: [ParseWarning]);
        }

        var references = new List<FormulaReference>();
        var warnings = new HashSet<string>(StringComparer.Ordinal);
        var conditional = false;
        var operands = new List<FormulaOperand>();
        var stack = new Stack<(FormulaNode Node, bool CanSubstitute, bool AcceptsText)>();
        // "=A1" on its own shows A1's value whatever its type.
        stack.Push((root, true, true));
        while (stack.TryPop(out var entry))
        {
            var (node, canSubstitute, acceptsText) = entry;
            var oldCount = references.Count;
            switch (node.Kind)
            {
                case FormulaNodeKind.Reference:
                    _areas.Add(node.Sheet ?? sheet, node.Area, null, references, warnings);
                    break;
                case FormulaNodeKind.Name:
                    _names.Add(node.Text!, node.Sheet ?? sheet, references, warnings);
                    break;
                case FormulaNodeKind.StructuredColumn:
                    node = StructuredTableReferenceResolver.NormalizeThisRowShorthand(formula, offset, node);
                    if (_tableResolver.Resolve(node, sheet, formulaAddress, out var tableSheet, out var tableArea) is not { } issue)
                    {
                        var start = offset + node.Span.Start;
                        var end = start + node.Span.Length;
                        var label = start >= 0 && end > start && end <= formula.Length
                            ? formula[start..end]
                            : $"{node.Text}[{node.FirstColumn}]";
                        _areas.Add(tableSheet, tableArea, label, references, warnings);
                    }
                    else
                        warnings.Add(issue);

                    // Only same-row single-cell references can be shown as scalar values.
                    canSubstitute &= node.StructuredArea == StructuredReferenceArea.ThisRow;
                    break;
                case FormulaNodeKind.Function:
                    if (FormulaOperands.Indirect(formula, offset, node, sheet, acceptsText, _areas) is { } indirect)
                        operands.Add(indirect with { LinkOnly = !canSubstitute });
                    conditional |= CheckFunction(node.Text!, warnings);
                    canSubstitute &= ExcelFunctions.UsesOnlyValues(ExcelFunctions.ShortName(node.Text!));
                    break;
                case FormulaNodeKind.Unsupported:
                    warnings.Add(node.Text!);
                    canSubstitute = false;
                    break;
            }
            if (references.Count == oldCount + 1)
            {
                // Where a value can stand in, show it; anywhere else (a range, VLOOKUP's table, ROW's argument)
                // keep the reference as written but still link it to its cell.
                if (canSubstitute && FormulaOperands.Substitute(formula, offset, node.Span, references[^1], acceptsText) is { } operand)
                    operands.Add(operand);
                else if (node.Kind == FormulaNodeKind.Reference
                    && FormulaOperands.ReferenceLink(formula, offset, node.Span, references[^1]) is { } link)
                    operands.Add(link);
                else if (node.Kind is FormulaNodeKind.Name or FormulaNodeKind.StructuredColumn
                    && FormulaOperands.NamedLink(formula, offset, node.Span, references[^1]) is { } named)
                    operands.Add(named);
            }
            if (node.Children is { } children)
            {
                // Text is meaningful only directly under a comparison, a join or a conditional function;
                // inside SUM or arithmetic a text value would change what the formula means.
                var childrenAcceptText = node.Kind == FormulaNodeKind.ComparisonOrJoin
                    || (node.Kind == FormulaNodeKind.Function
                        && ExcelFunctions.ShortName(node.Text!) is var name
                        && (ExcelFunctions.IsConditional(name) || ExcelFunctions.ReadsArgumentsAsText(name)));
                for (var i = children.Count - 1; i >= 0; i--)
                    stack.Push((children[i], canSubstitute, childrenAcceptText));
            }
        }

        var isStaticSum = IsStaticSum(formula, offset, root, references, warnings);
        var unresolved = warnings.Count == 0 ? null : warnings.ToArray();
        if (conditional)
            warnings.Add(ConditionalAdvisory);
        return new([.. references.Distinct()], [.. warnings], operands.Count == 0 ? null : [.. operands],
            isStaticSum, unresolved);
    }

    /// <summary>A SUM of fixed, fully resolved cells, ranges, names or whole table columns and nothing else.</summary>
    private static bool IsStaticSum(string formula, int offset, FormulaNode root, List<FormulaReference> references,
        HashSet<string> warnings) =>
        root.Kind == FormulaNodeKind.Function
        && string.Equals(root.Text, "SUM", StringComparison.OrdinalIgnoreCase)
        && root.Children is { Count: > 0 } arguments
        && arguments.All(arg => arg.Kind is FormulaNodeKind.Reference or FormulaNodeKind.Name
            || (arg.Kind == FormulaNodeKind.StructuredColumn
                && StructuredTableReferenceResolver.NormalizeThisRowShorthand(formula, offset, arg).StructuredArea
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
}
