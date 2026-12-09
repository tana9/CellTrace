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

        var candidates = _names[name];
        var definition = candidates.FirstOrDefault(n => string.Equals(n.SheetScope, scope, StringComparison.OrdinalIgnoreCase))
            ?? candidates.FirstOrDefault(n => n.SheetScope is null);
        if (definition is null)
        {
            warnings.Add("未解決の名前または参照: " + name);
            return;
        }

        if (!_parsedNames.TryGetValue(definition, out var parsed))
        {
            parsed = FormulaTree.Parse(definition.RefersTo, out _);
            _parsedNames[definition] = parsed;
        }

        var target = parsed?.Sheet ?? definition.SheetScope;
        if (parsed is { Kind: FormulaNodeKind.Reference } && target is not null
            && IsFixed(parsed.Area.First) && IsFixed(parsed.Area.Second))
        {
            areas.Add(target, parsed.Area, definition.Name, references, warnings);
            return;
        }

        var literal = definition.RefersTo.Trim().TrimStart('=').Trim();
        if (parsed is { Kind: FormulaNodeKind.Literal }
            || double.TryParse(literal, NumberStyles.Float, CultureInfo.InvariantCulture, out var num) && double.IsFinite(num))
        {
            references.Add(new(Alias: definition.Name, Literal: literal));
            return;
        }
        warnings.Add("固定のセル範囲ではない名前: " + definition.Name);
    }

    private static bool IsFixed(RowCol point) =>
        point.RowType != ReferenceAxisType.Relative && point.ColumnType != ReferenceAxisType.Relative;
}
