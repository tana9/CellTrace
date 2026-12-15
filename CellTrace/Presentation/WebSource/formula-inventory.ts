'use strict';
// The workbook's formulas, sorted by sheet and position, with per-column counts for the formula list.

interface FormulaListRow extends CellKey {
  item: CellDto;
  column: number;
  row: number;
  /** The formula as shown, other workbooks named by file; empty for a typed value. */
  shown: string;
  searchText: string;
}
interface FormulaColumnCount {
  count: number;
  first: number;
  last: number;
}
interface FormulaSheetRows {
  name: string;
  hidden: boolean;
  rows: FormulaListRow[];
  /** The rows that are formulas, without the typed values the review flags. */
  formulas: number;
  columns: Map<number, FormulaColumnCount>;
}
interface FormulaInventory {
  sheets: Map<string, FormulaSheetRows>;
  allColumns: Map<number, FormulaColumnCount>;
  total: number;
  /** How many formulas use each of the other workbooks, by link number, and how many use any. */
  externals: Map<number, number>;
  external: number;
}

function buildFormulaInventory(sheets: Iterable<ViewerSheet>): FormulaInventory {
  const inventory: FormulaInventory = {
    sheets: new Map(),
    allColumns: new Map(),
    total: 0,
    externals: new Map(),
    external: 0,
  };
  for (const sheet of sheets) {
    const rows = formulaRows(sheet);
    const columns = new Map<number, FormulaColumnCount>();
    for (const row of rows) {
      // A value the review flags is listed with the formulas, but the counts stay counts of formulas.
      if (!row.item.formula) continue;
      countFormulaColumn(columns, row);
      countFormulaColumn(inventory.allColumns, row);
      const externals = row.item.analysis?.externalBooks ?? [];
      if (externals.length) inventory.external++;
      for (const n of externals) inventory.externals.set(n, (inventory.externals.get(n) ?? 0) + 1);
    }
    const formulas = rows.filter(row => row.item.formula).length;
    inventory.total += formulas;
    inventory.sheets.set(sheet.name, { name: sheet.name, hidden: sheet.isHidden === true, rows, formulas, columns });
  }
  return inventory;
}
/**
 * The sheet's formula cells, top to bottom and then left to right. While the formula review is on, a typed value
 * it flags (a number where its neighbours have a formula) is listed too.
 */
function formulaRows(sheet: ViewerSheet): FormulaListRow[] {
  const rows: FormulaListRow[] = [];
  for (const item of sheet.cells) {
    if (!item.formula && !(review.enabled && sheet.reviewByAddress.has(item.address))) continue;
    const position = pt(item.address);
    if (!position) continue;
    const formula = item.formula ?? '';
    const shown = writtenFormula(formula, item.analysis?.operands);
    rows.push({
      sheet: sheet.name,
      addr: position.addr,
      item,
      column: position.c,
      row: position.r,
      shown,
      searchText: foldFormulaQuery(shown === formula ? formula : shown + '\n' + formula),
    });
  }
  return rows.sort((a, b) => a.row - b.row || a.column - b.column);
}
function countFormulaColumn(columns: Map<number, FormulaColumnCount>, row: FormulaListRow) {
  const item = columns.get(row.column);
  if (item) {
    item.count++;
    item.first = Math.min(item.first, row.row);
    item.last = Math.max(item.last, row.row);
  } else columns.set(row.column, { count: 1, first: row.row, last: row.row });
}
/** Cells of one sheet with one formula shape, each next to another; one cell when nothing joins it. */
interface FormulaListGroup {
  /** Indexes into the rows the groups were made from, in sheet order. */
  members: number[];
  /** E4:E7 when the members fill their rectangle, otherwise the first cell with the count of the rest. */
  label: string;
}

/**
 * Groups formula cells that share a shape and touch above, below or to the side: a formula filled down a
 * column or across a row becomes one group. A cell breaking the run splits it, so it stands out on its own.
 * The groups are ordered by their first cell.
 */
function groupFormulaRows(rows: readonly FormulaListRow[]): FormulaListGroup[] {
  const parent = rows.map((_, i) => i);
  const root = (i: number): number => {
    while (parent[i] !== i) i = parent[i] = parent[parent[i]!]!;
    return i;
  };
  const at = new Map<string, number>();
  rows.forEach((row, i) => {
    if (row.item.formulaShape != null) at.set(cellId(row.sheet, a1(row.row, row.column)), i);
  });
  rows.forEach((row, i) => {
    const shape = row.item.formulaShape;
    if (shape == null) return;
    for (const [r, c] of [
      [row.row - 1, row.column],
      [row.row, row.column - 1],
    ] as const) {
      const j = r > 0 && c > 0 ? at.get(cellId(row.sheet, a1(r, c))) : undefined;
      if (j !== undefined && rows[j]!.item.formulaShape === shape) parent[root(i)] = root(j);
    }
  });
  const byRoot = new Map<number, number[]>();
  rows.forEach((_, i) => {
    const key = root(i);
    const members = byRoot.get(key);
    if (members) members.push(i);
    else byRoot.set(key, [i]);
  });
  return [...byRoot.values()]
    .sort((a, b) => a[0]! - b[0]!)
    .map(members => ({ members, label: formulaGroupLabel(members.map(i => rows[i]!)) }));
}
function formulaGroupLabel(cells: readonly FormulaListRow[]): string {
  const first = cells[0]!;
  if (cells.length === 1) return first.addr;
  let r1 = first.row,
    r2 = first.row,
    c1 = first.column,
    c2 = first.column;
  for (const cell of cells) {
    r1 = Math.min(r1, cell.row);
    r2 = Math.max(r2, cell.row);
    c1 = Math.min(c1, cell.column);
    c2 = Math.max(c2, cell.column);
  }
  return (r2 - r1 + 1) * (c2 - c1 + 1) === cells.length
    ? a1(r1, c1) + ':' + a1(r2, c2)
    : first.addr + ' ほか' + (cells.length - 1) + '件';
}
function foldFormulaQuery(text: string): string {
  return text.normalize('NFKC').toLowerCase();
}
