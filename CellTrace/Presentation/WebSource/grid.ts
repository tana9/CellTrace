'use strict';
// The sheet grid: which cells fit on screen, creating the table, its column headers and row heights, and drawing it again.

// ---- Sheet grid -----------------------------------------------------------------------------

interface GridCell {
  button: HTMLButtonElement;
  r: number;
  c: number;
  label: string;
  merge?: Bounds;
  item?: CellDto;
  /** Excel's colours, font and borders for the cell, if it has any. */
  look?: CellLook;
  title: string;
  /** How many pixels the cell's text may run into the empty cells on its right; 0 keeps it in its cell. */
  spill: number;
  /** The text in its own element, once it may run over: the button clips it, this element does not. */
  spillText?: HTMLElement;
}
interface GridView {
  sheet: ViewerSheet;
  r0: number;
  c0: number;
  rows: number;
  columns: number;
  /** The hidden row drawn with its cells because the selection is in it; 0 for none. */
  hiddenSelection: number;
  cells: GridCell[];
  rowHeads: Map<number, HTMLElement>;
  columnHeads: Map<number, HTMLElement>;
}
/**
 * How many rows of the usual height and columns fit on screen, and the rows' space in pixels. The window of cells
 * holds more rows where they are low or hidden, so that the rows that show still fill the space.
 */
let gridCapacity = { rows: 22, columns: 10, rowSpace: 22 * gridRowHeight };
/** The most rows a window shows, to keep the table's size bounded. */
const maximumGridRows = 300;
/**
 * The most rows a window holds, hidden ones included. A hidden row is drawn as its heading alone, without cells, so a
 * long run of them costs little and the rows after it still fill the screen.
 */
const maximumWindowRows = 5000;
// The cells on screen. Moving inside the same window only redecorates them instead of rebuilding the table.
let grid: GridView | null = null;

function getGridCapacity(columnWidth = defaultColumnWidth) {
  const scroll = $('sheet-scroll');
  const height = book.reportMode
    ? document.documentElement.clientHeight - 235
    : typeof getComputedStyle === 'function'
      ? sheetScrollHeight(scroll)
      : NaN;
  // Keep the usual window at 22 × 10; show more cells when there is space without making the DOM unbounded.
  const rows = Number.isFinite(height)
    ? Math.min(100, Math.max(22, Math.ceil((height - gridRowHeight) / gridRowHeight)))
    : 22;
  return {
    rows,
    columns: Math.min(32, Math.max(10, Math.ceil((scroll.clientWidth - rowHeadingWidth) / columnWidth) || 10)),
    rowSpace: rows * gridRowHeight,
  };
}
/**
 * The sheet's height: its cap in a narrow window, which scrolls the page; otherwise the height it is given, for
 * the sheet stretches to the window's bottom edge.
 */
function sheetScrollHeight(scroll: HTMLElement): number {
  const cap = parseFloat(getComputedStyle(scroll).maxHeight);
  return Number.isFinite(cap) ? cap : scroll.clientHeight || NaN;
}
function gridWindow(sheet: ViewerSheet, p: CellPosition) {
  const { rows: usualRows, columns, rowSpace } = gridCapacity;
  const r0 = p.r <= usualRows ? 1 : Math.min(1048577 - usualRows, p.r - 5);
  const c0 = p.c <= columns ? 1 : Math.min(16385 - columns, p.c - 3);
  // A hidden row keeps its cells only where the selection is, so that the cell can be selected.
  const hiddenSelection = rowIsHidden(sheet, p.r) ? p.r : 0;
  return { r0, c0, rows: windowRows(sheet, r0, usualRows, rowSpace), columns, hiddenSelection };
}
/**
 * The rows the window holds from r0: at least the usual number, and more while the rows so far, low or hidden ones
 * among them, are too few to fill the space.
 */
function windowRows(sheet: ViewerSheet, r0: number, usualRows: number, rowSpace: number) {
  let rows = 0,
    shown = 0,
    filled = 0;
  while (
    r0 + rows <= 1048576 &&
    shown < maximumGridRows &&
    rows < maximumWindowRows &&
    (rows < usualRows || filled < rowSpace)
  ) {
    const height = rowHeight(sheet, r0 + rows);
    filled += height;
    if (height) shown++;
    rows++;
  }
  return rows;
}
function drawCurrentGrid(sheet: ViewerSheet, point: CellPosition) {
  gridCapacity = getGridCapacity(sheet.defaultColumnWidthPx);
  const { addr } = here();
  const frame = gridWindow(sheet, point);
  if (
    !grid ||
    grid.sheet !== sheet ||
    grid.r0 !== frame.r0 ||
    grid.c0 !== frame.c0 ||
    grid.rows !== frame.rows ||
    grid.columns !== frame.columns ||
    grid.hiddenSelection !== frame.hiddenSelection
  )
    grid = buildGrid(sheet, frame);
  showGridRange(frame, sheet);
  return decorateGrid(grid, point, addr, currentGridHighlight());
}
/** The window's range, and whether the sheet had too many formatted empty cells to show them all. */
function showGridRange({ r0, c0, rows, columns }: GridFrame, sheet: ViewerSheet) {
  const status = $('status');
  status.textContent =
    '表示範囲 ' +
    a1(r0, c0) +
    '〜' +
    a1(r0 + rows - 1, c0 + columns - 1) +
    (sheet.blankCellsOmitted ? '（空のセルの書式を一部省略）' : '');
  if (sheet.blankCellsOmitted) status.setAttribute('title', omittedBlankCellsNote);
  else status.removeAttribute('title');
}
const omittedBlankCellsNote =
  '塗りや罫線だけのセルが1シートの上限（1万件）を超えたため、一部のセルは書式なしで表示しています。値・数式のあるセルと、行・列全体の書式は省略していません。';
type GridFrame = ReturnType<typeof gridWindow>;
/** The merge covering each cell of the window, looked up once instead of scanning every merge for every cell. */
function mergesInWindow(merges: readonly Bounds[], { r0, c0, rows, columns }: GridFrame): (Bounds | undefined)[] {
  const rN = r0 + rows - 1,
    cN = c0 + columns - 1;
  const mergeAt: (Bounds | undefined)[] = new Array(rows * columns);
  for (const m of merges) {
    if (m.r2 < r0 || m.r1 > rN || m.c2 < c0 || m.c1 > cN) continue;
    for (let r = Math.max(r0, m.r1); r <= Math.min(rN, m.r2); r++)
      for (let c = Math.max(c0, m.c1); c <= Math.min(cN, m.c2); c++) mergeAt[(r - r0) * columns + (c - c0)] = m;
  }
  return mergeAt;
}
function buildGrid(s: ViewerSheet, frame: GridFrame): GridView {
  const { r0, c0, rows, columns, hiddenSelection } = frame;
  const rN = r0 + rows - 1,
    cN = c0 + columns - 1;
  const table = $('grid'),
    scroll = $('sheet-scroll');
  const mergeAt = mergesInWindow(s.merges, frame);
  describeGrid(table);
  const { columns: colgroup, head, columnHeads } = renderColumnHeaders(s, c0, cN, table, scroll);
  const body = el('tbody');
  const cells: GridCell[] = [];
  const rowHeads = new Map<number, HTMLElement>();
  for (let i = r0; i <= rN; i++) {
    const tr = el('tr');
    applyRowHeight(tr, rowHeight(s, i));
    const th = el('th', String(i));
    th.scope = 'row';
    th.setAttribute('aria-rowindex', String(i + 1));
    th.setAttribute('aria-colindex', '1');
    rowHeads.set(i, th);
    tr.setAttribute('aria-rowindex', String(i + 1));
    tr.append(th);
    // A hidden row draws only the merged areas that start in it and the selected cell.
    const bare = i !== hiddenSelection && rowIsHidden(s, i);
    for (let j = c0; j <= cN; j++) {
      const m = mergeAt[(i - r0) * columns + (j - c0)];
      // A merged area is drawn once, from its first cell inside the window.
      if (m && (i !== Math.max(r0, m.r1) || j !== Math.max(c0, m.c1))) continue;
      if (bare && !m) continue;
      const gridCell = gridCellAt(s.name, i, j, m);
      gridCell.look = cellLookAt(s, gridCell);
      applyCellLook(gridCell.button, gridCell.look);
      cells.push(gridCell);
      const td = gridCellElement(gridCell, rN, cN);
      // A hidden column has no width, so its borders would show as stray lines.
      if (!columnIsHidden(s, j)) applyCellBorders(td, gridCell.look);
      tr.append(td);
    }
    body.append(tr);
  }
  table.replaceChildren(colgroup, head, body);
  const view = { sheet: s, r0, c0, rows, columns, hiddenSelection, cells, rowHeads, columnHeads };
  applyGridSpill(view);
  return view;
}

// The cell drawn at row r, column c; a merged area shows its top-left cell.
function gridCellAt(sheet: string, r: number, c: number, merge: Bounds | undefined): GridCell {
  const label = merge ? a1(merge.r1, merge.c1) : a1(r, c),
    item = cell(sheet, label);
  return {
    button: button(gridText(item), () => go(state(sheet, label), { focusGrid: true, record: false })),
    r,
    c,
    label,
    merge,
    item,
    title: cellName(sheet, label) + (item ? ': ' + display(item) : ''),
    spill: 0,
  };
}

// The table cell holding the cell's button; a merged area spans up to the window's last row and column.
function gridCellElement(gridCell: GridCell, lastRow: number, lastColumn: number) {
  const td = el('td'),
    m = gridCell.merge;
  td.setAttribute('role', 'presentation');
  gridCell.button.setAttribute('role', 'gridcell');
  gridCell.button.setAttribute('aria-rowindex', String(gridCell.r + 1));
  gridCell.button.setAttribute('aria-colindex', String(gridCell.c + 1));
  if (m) {
    td.colSpan = Math.min(lastColumn, m.c2) - gridCell.c + 1;
    td.rowSpan = Math.min(lastRow, m.r2) - gridCell.r + 1;
    if (td.colSpan > 1) gridCell.button.setAttribute('aria-colspan', String(td.colSpan));
    if (td.rowSpan > 1) gridCell.button.setAttribute('aria-rowspan', String(td.rowSpan));
    td.className = 'merged';
  } else if (gridCell.item?.formula) td.className = 'sum';
  td.append(gridCell.button);
  return td;
}
/** Tells assistive technology the table is a grid the size of a whole sheet, of which a window is drawn. */
function describeGrid(table: HTMLTableElement) {
  table.setAttribute('role', 'grid');
  table.setAttribute('aria-rowcount', '1048577');
  table.setAttribute('aria-colcount', '16385');
}
/** The column widths and the header row of the window's columns, each header with its width handle. */
function renderColumnHeaders(
  sheet: ViewerSheet,
  first: number,
  last: number,
  table: HTMLTableElement,
  scroll: HTMLElement,
) {
  const columns = el('colgroup'),
    gutter = el('col');
  gutter.style.width = rowHeadingWidth + 'px';
  columns.append(gutter);
  const head = el('thead'),
    top = el('tr');
  top.setAttribute('aria-rowindex', '1');
  const columnHeads = new Map<number, HTMLElement>();
  const corner = el('th', '');
  corner.scope = 'col';
  corner.setAttribute('aria-label', '行番号');
  corner.setAttribute('aria-colindex', '1');
  top.append(corner);
  const width = (column: number) => columnWidth(sheet, column);
  const updateGridWidth = () => {
    let total = rowHeadingWidth;
    for (let column = first; column <= last; column++) total += width(column);
    table.style.width = total + 'px';
  };
  for (let column = first; column <= last; column++) {
    const col = el('col'),
      th = el('th', ab(column));
    th.className = columnHeadClass(sheet, column, undefined);
    col.style.width = width(column) + 'px';
    columns.append(col);
    th.scope = 'col';
    th.setAttribute('aria-colindex', String(column + 1));
    columnHeads.set(column, th);
    th.append(columnWidthHandle(sheet, column, col, th, scroll, updateGridWidth));
    top.append(th);
  }
  head.append(top);
  updateGridWidth();
  return { columns, head, columnHeads };
}
/** The handle that changes a column's width, and what follows a change: the table's width and the spilled text. */
function columnWidthHandle(
  sheet: ViewerSheet,
  column: number,
  col: HTMLElement,
  th: HTMLElement,
  scroll: HTMLElement,
  updateGridWidth: () => void,
) {
  const handle = el('span');
  handle.className = 'column-resizer';
  handle.title = ab(column) + '列の幅を調整（左右矢印キーで変更、Homeまたはダブルクリックでリセット）';
  attachColumnResizer(
    handle,
    () => columnWidth(sheet, column),
    pixels => {
      sheet.widths.set(column, pixels);
      col.style.width = pixels + 'px';
      th.className = columnHeadClass(sheet, column, pt(here().addr)?.c);
      updateGridWidth();
      if (grid) applyGridSpill(grid);
    },
    scroll,
    excelColumnWidth(sheet, column),
    ab(column),
  );
  return handle;
}
function resizeCurrentGrid() {
  if (!nav.current) return;
  const sheet = book.sheets.get(norm(nav.current.sheet)),
    point = pt(nav.current.addr);
  if (!sheet || !point) return;
  const capacity = getGridCapacity(sheet.defaultColumnWidthPx);
  if (capacity.rows === gridCapacity.rows && capacity.columns === gridCapacity.columns) return;
  const table = $('grid'),
    scroll = $('sheet-scroll');
  const focused = table.contains(document.activeElement);
  const position = readScroll(scroll);
  const selection = drawCurrentGrid(sheet, point);
  setScroll(scroll, position);
  if (focused && selection) {
    selection.focus({ preventScroll: true });
    keepCellVisible(scroll, table, selection);
  }
}
