using CellTrace.Domain.Workbooks;

namespace CellTrace.Application.Workbooks;

/// <summary>
/// Finds the formulas that refer back to themselves, directly or through other formulas on any sheet. Each such
/// cell is flagged with the other cells of its loop. Only references the analysis resolved are followed.
/// </summary>
internal static class CircularReferenceReview
{
    /// <summary>Beyond this many reference steps the workbook is too large to check quickly, and nothing is flagged.</summary>
    private const int EdgeLimit = 5_000_000;
    private const int CellsShown = 20;

    /// <summary>The flagged cells, by sheet name.</summary>
    public static Dictionary<string, FormulaReviewFinding[]> Find(WorkbookSnapshot workbook)
    {
        var graph = FormulaGraph.Build(workbook);
        var findings = new Dictionary<string, List<FormulaReviewFinding>>(SheetNameComparison.Comparer);
        if (graph is null)
            return [];
        foreach (var loop in graph.Loops())
        {
            var names = loop.Select(graph.Name).ToArray();
            foreach (var node in loop)
            {
                var (sheet, address) = graph.Nodes[node];
                var others = names.Where(name => name != graph.Name(node)).Take(CellsShown).ToArray();
                if (!findings.TryGetValue(sheet, out var list))
                    findings[sheet] = list = [];
                list.Add(new(address, FormulaReviewKind.CircularReference, "", "", "", others));
            }
        }
        return findings.ToDictionary(e => e.Key, e => e.Value.ToArray(), SheetNameComparison.Comparer);
    }

    /// <summary>The formula cells and, for each, the formula cells its references cover.</summary>
    private sealed class FormulaGraph
    {
        public List<(string Sheet, string Address)> Nodes { get; } = [];
        private readonly List<int[]> _edges = [];
        private readonly List<string> _sheetOrder;

        private FormulaGraph(List<string> sheetOrder) => _sheetOrder = sheetOrder;

        public string Name(int node) => Nodes[node].Sheet + "!" + Nodes[node].Address;

        public static FormulaGraph? Build(WorkbookSnapshot workbook)
        {
            var graph = new FormulaGraph([.. workbook.Sheets.Select(s => s.Name)]);
            // Each sheet's formula cells by column, sorted by row, to find those inside a range quickly.
            var columns = new Dictionary<string, Dictionary<int, List<(int Row, int Node)>>>(SheetNameComparison.Comparer);
            var formulas = new List<CellSnapshot>();
            foreach (var sheet in workbook.Sheets)
            {
                var byColumn = columns[sheet.Name] = [];
                foreach (var cell in sheet.Cells)
                {
                    if (cell.Formula is null || cell.Analysis is null || !CellPoint.TryParse(cell.Address, out var point))
                        continue;
                    var node = graph.Nodes.Count;
                    graph.Nodes.Add((sheet.Name, cell.Address));
                    formulas.Add(cell);
                    if (!byColumn.TryGetValue(point.Column, out var rows))
                        byColumn[point.Column] = rows = [];
                    rows.Add((point.Row, node));
                }
                foreach (var rows in byColumn.Values)
                    rows.Sort((a, b) => a.Row.CompareTo(b.Row));
            }
            var edgeCount = 0L;
            foreach (var cell in formulas)
            {
                var targets = new HashSet<int>();
                foreach (var reference in cell.Analysis!.Refs)
                {
                    if (reference.Sheet is null || reference.Literal is not null
                        || !columns.TryGetValue(reference.Sheet, out var byColumn))
                        continue;
                    foreach (var (column, rows) in byColumn)
                    {
                        if (column < reference.C1 || column > reference.C2)
                            continue;
                        for (var i = FirstAtOrAfter(rows, reference.R1); i < rows.Count && rows[i].Row <= reference.R2; i++)
                            targets.Add(rows[i].Node);
                    }
                    if ((edgeCount += targets.Count) > EdgeLimit)
                        return null;
                }
                graph._edges.Add([.. targets]);
            }
            return graph;
        }

        private static int FirstAtOrAfter(List<(int Row, int Node)> rows, int row)
        {
            int low = 0, high = rows.Count;
            while (low < high)
            {
                var middle = (low + high) >>> 1;
                if (rows[middle].Row < row) low = middle + 1;
                else high = middle;
            }
            return low;
        }

        /// <summary>
        /// The loops: groups of cells that each reach all the others (Tarjan's strongly connected components, without
        /// recursion so long chains do not overflow the stack), and single cells that refer to themselves.
        /// </summary>
        public IEnumerable<int[]> Loops()
        {
            var index = new int[Nodes.Count];
            var low = new int[Nodes.Count];
            var onStack = new bool[Nodes.Count];
            Array.Fill(index, -1);
            var stack = new Stack<int>();
            var counter = 0;
            for (var start = 0; start < Nodes.Count; start++)
            {
                if (index[start] >= 0)
                    continue;
                var work = new Stack<(int Node, int Edge)>();
                work.Push((start, 0));
                index[start] = low[start] = counter++;
                stack.Push(start);
                onStack[start] = true;
                while (work.TryPop(out var frame))
                {
                    var (node, edge) = frame;
                    var edges = _edges[node];
                    if (edge < edges.Length)
                    {
                        work.Push((node, edge + 1));
                        var next = edges[edge];
                        if (index[next] < 0)
                        {
                            index[next] = low[next] = counter++;
                            stack.Push(next);
                            onStack[next] = true;
                            work.Push((next, 0));
                        }
                        else if (onStack[next])
                            low[node] = Math.Min(low[node], index[next]);
                        continue;
                    }
                    if (work.TryPeek(out var parent))
                        low[parent.Node] = Math.Min(low[parent.Node], low[node]);
                    if (low[node] != index[node])
                        continue;
                    var group = new List<int>();
                    int member;
                    do
                    {
                        member = stack.Pop();
                        onStack[member] = false;
                        group.Add(member);
                    } while (member != node);
                    if (group.Count > 1 || edges.Contains(node))
                        yield return [.. group.OrderBy(n => _sheetOrder.IndexOf(Nodes[n].Sheet)).ThenBy(n => n)];
                }
            }
        }
    }
}
