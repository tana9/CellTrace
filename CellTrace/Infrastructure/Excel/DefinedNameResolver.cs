using System.Globalization;
using CellTrace.Domain.Workbooks;
using ClosedXML.Parser;

namespace CellTrace.Infrastructure.Excel;

/// <summary>
/// Resolves a defined name to the fixed range or constant it refers to. A sheet-scoped name wins over a
/// workbook-wide one; each definition is parsed once.
/// </summary>
internal sealed class DefinedNameResolver(IEnumerable<NameSnapshot> definedNames, SheetAreas areas)
{
    private readonly ILookup<string, NameSnapshot> _names = definedNames.ToLookup(n => n.Name, StringComparer.OrdinalIgnoreCase);
    private readonly Dictionary<NameSnapshot, FormulaNode?> _parsedNames = [];

    /// <summary>Adds what <paramref name="name"/> refers to from <paramref name="scope"/>, or a warning.</summary>
    public void Add(string name, string scope, List<FormulaReference> references, HashSet<string> warnings)
    {
        if (!areas.Contains(scope))
        {
            warnings.Add("シート名を解決できません: " + scope);
            return;
        }

        if (Definition(name, scope) is not { } definition)
        {
            warnings.Add("未解決の名前または参照: " + name);
            return;
        }

        var parsed = Parse(definition);
        var target = parsed?.Sheet ?? definition.SheetScope;
        if (parsed is { Kind: FormulaNodeKind.Reference } && target is not null
            && IsFixed(parsed.Area.First) && IsFixed(parsed.Area.Second))
        {
            areas.Add(target, parsed.Area, definition.Name, references, warnings);
            return;
        }

        if (Literal(definition, parsed) is { } literal)
        {
            references.Add(new(Alias: definition.Name, Literal: literal));
            return;
        }
        warnings.Add("固定のセル範囲ではない名前: " + definition.Name);
    }

    /// <summary>The fixed cell or range of another workbook the name stands for, as in =[1]Data!$B$3, and the name.</summary>
    public (FormulaNode Node, string Alias)? External(string name, string scope) =>
        areas.Contains(scope) && Definition(name, scope) is { } definition
        && Parse(definition) is { Kind: FormulaNodeKind.ExternalReference } parsed
        && IsFixed(parsed.Area.First) && IsFixed(parsed.Area.Second)
            ? (parsed, definition.Name)
            : null;

    /// <summary>
    /// The numbers of the other workbooks the name's definition uses, such as 1 for =[1]Data!$B$3, also through the
    /// names used in it.
    /// </summary>
    public IReadOnlySet<int> ExternalBooks(string name, string scope)
    {
        var books = new SortedSet<int>();
        var seen = new HashSet<NameSnapshot>();
        var stack = new Stack<FormulaNode>([new(FormulaNodeKind.Name, name)]);
        while (stack.TryPop(out var node))
        {
            if (node.Book is { } book)
                books.Add(book);
            // Each definition once: names can refer to each other in a circle.
            if (node.Kind == FormulaNodeKind.Name && Definition(node.Text!, node.Sheet ?? scope) is { } definition
                && seen.Add(definition) && Parse(definition) is { } parsed)
                stack.Push(parsed);
            foreach (var child in node.Children ?? [])
                stack.Push(child);
        }
        return books;
    }

    /// <summary>The name as seen from <paramref name="scope"/>: the sheet's own name first, then the workbook's.</summary>
    private NameSnapshot? Definition(string name, string scope)
    {
        var candidates = _names[name];
        return candidates.FirstOrDefault(n => SheetNameComparison.Same(n.SheetScope, scope))
            ?? candidates.FirstOrDefault(n => n.SheetScope is null);
    }

    private FormulaNode? Parse(NameSnapshot definition)
    {
        if (!_parsedNames.TryGetValue(definition, out var parsed))
        {
            parsed = FormulaTree.Parse(definition.RefersTo, out _);
            _parsedNames[definition] = parsed;
        }
        return parsed;
    }

    /// <summary>The constant the name stands for, without the leading =; null when it is not a constant.</summary>
    private static string? Literal(NameSnapshot definition, FormulaNode? parsed)
    {
        var literal = definition.RefersTo.Trim().TrimStart('=').Trim();
        return parsed is { Kind: FormulaNodeKind.Literal }
            || double.TryParse(literal, NumberStyles.Float, CultureInfo.InvariantCulture, out var num) && double.IsFinite(num)
            ? literal
            : null;
    }

    private static bool IsFixed(RowCol point) =>
        point.RowType != ReferenceAxisType.Relative && point.ColumnType != ReferenceAxisType.Relative;
}
