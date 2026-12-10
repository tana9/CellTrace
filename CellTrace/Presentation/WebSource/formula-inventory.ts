'use strict';
// The workbook's formulas, sorted by sheet and position, with per-column counts for the formula list.

interface FormulaListRow extends CellKey {
  item: CellDto;
  column: number;
  row: number;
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
  columns: Map<number, FormulaColumnCount>;
}
interface FormulaInventory {
  sheets: Map<string, FormulaSheetRows>;
  allColumns: Map<number, FormulaColumnCount>;
  total: number;
}

function buildFormulaInventory(sheets: Iterable<ViewerSheet>): FormulaInventory {
  const inventory: FormulaInventory = { sheets: new Map(), allColumns: new Map(), total: 0 };
  for (const sheet of sheets) {
    const rows = formulaRows(sheet);
    const columns = new Map<number, FormulaColumnCount>();
    for (const row of rows) {
      countFormulaColumn(columns, row);
      countFormulaColumn(inventory.allColumns, row);
    }
    inventory.total += rows.length;
    inventory.sheets.set(sheet.name, { name: sheet.name, hidden: sheet.isHidden === true, rows, columns });
  }
  return inventory;
}
/** The sheet's formula cells, top to bottom and then left to right. */
function formulaRows(sheet: ViewerSheet): FormulaListRow[] {
  const rows: FormulaListRow[] = [];
  for (const item of sheet.cells) {
    if (!item.formula) continue;
    const position = pt(item.address);
    if (!position) continue;
    rows.push({
      sheet: sheet.name,
      addr: position.addr,
      item,
      column: position.c,
      row: position.r,
      searchText: foldFormulaQuery(item.formula),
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
function foldFormulaQuery(text: string): string {
  return text.normalize('NFKC').toLowerCase();
}
