using CellTrace.Domain.Workbooks;

namespace CellTrace.Infrastructure.Excel;

/// <summary>
/// Finds a formula's lookup and reference function calls (VLOOKUP, MATCH, INDEX, OFFSET, ...) and describes their
/// arguments, so the viewer can estimate from the saved values which row or cell each call used. Nothing is
/// calculated here.
/// </summary>
internal static class FormulaLookups
{
    private static readonly HashSet<string> Functions =
    [
        with(StringComparer.OrdinalIgnoreCase),
        "VLOOKUP", "HLOOKUP", "XLOOKUP", "MATCH", "XMATCH", "INDEX", "OFFSET"
    ];

    /// <summary>
    /// The outermost lookup calls in formula order; null when there are none. <paramref name="resolve"/> turns a
    /// cell, range, name or table reference into the one reference it stands for, or null.
    /// </summary>
    public static LookupCall[]? Collect(FormulaNode root, Func<FormulaNode, FormulaReference?> resolve)
    {
        var calls = new List<LookupCall>();
        var stack = new Stack<FormulaNode>();
        stack.Push(root);
        while (stack.TryPop(out var node))
        {
            if (Call(node, resolve, node == root) is { } call)
            {
                calls.Add(call);
                continue;
            }
            if (node.Children is { } children)
            {
                for (var i = children.Count - 1; i >= 0; i--)
                    stack.Push(children[i]);
            }
        }
        return calls.Count == 0 ? null : [.. calls];
    }

    private static LookupCall? Call(FormulaNode node, Func<FormulaNode, FormulaReference?> resolve, bool whole)
    {
        if (node.Kind != FormulaNodeKind.Function || node.Children is not { } args)
            return null;
        var name = ExcelFunctions.ShortName(node.Text!);
        if (!Functions.Contains(name))
            return null;
        return new(name.ToUpperInvariant(), [.. args.Select(arg => Argument(arg, resolve))], whole);
    }

    /// <summary>One argument as the viewer reads it: a constant, a cell or range, a lookup call, or none of them.</summary>
    internal static LookupArgument Argument(FormulaNode node, Func<FormulaNode, FormulaReference?> resolve) => node switch
    {
        { Kind: FormulaNodeKind.Literal, Text: { } text } => new(Literal: text),
        { Kind: FormulaNodeKind.Expression, Text: "-", Children: [{ Kind: FormulaNodeKind.Literal, Text: { } number }] }
            when !number.StartsWith('"') && number is not ("TRUE" or "FALSE") => new(Literal: "-" + number),
        {
            Kind: FormulaNodeKind.Reference or FormulaNodeKind.Name or FormulaNodeKind.StructuredColumn
            or FormulaNodeKind.ExternalReference
        } =>
            resolve(node) switch
            {
                { Literal: { } literal } => new(Literal: ConstantText(literal)),
                { Sheet: not null } reference => new(Reference: reference),
                _ => new()
            },
        { Kind: FormulaNodeKind.Function } when Call(node, resolve, false) is { } call => new(Call: call),
        _ => new()
    };

    /// <summary>A named constant, or another workbook's kept value, as the formula's own literals are written: text keeps only its leading quote.</summary>
    private static string ConstantText(string literal) =>
        literal.Length >= 2 && literal[0] == '"' && literal[^1] == '"'
            ? "\"" + literal[1..^1].Replace("\"\"", "\"", StringComparison.Ordinal)
            : literal;
}
