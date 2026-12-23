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
  /** The rows and columns Excel keeps in view, drawn before the window once it has moved past them. */
  frozenRows: number[];
  frozenColumns: number[];
  /** The merged area over each drawn cell, keyed by drawnKey. */
  mergeAt: Map<number, Bounds>;
  /** The drawn elements that stay in view while the sheet scrolls, and where each is pinned. */
  pinned: PinnedElement[];
}
interface PinnedElement {
  element: HTMLElement;
  /** The row it stays in view as; 0 for one that only stays at the left, such as a column heading. */
  row: number;
  /** The column it stays in view as; 0 for one that only stays at the top, such as a row heading. */
  column: number;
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
  const height = typeof getComputedStyle === 'function' ? sheetScrollHeight(scroll) : NaN;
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
/** The rows Excel keeps in view at the top of the sheet. */
function frozenRowCount(sheet: ViewerSheet): number {
  return Math.max(0, Math.min(1048575, sheet.frozenRows ?? 0));
}
/** The columns Excel keeps in view at the left of the sheet. */
function frozenColumnCount(sheet: ViewerSheet): number {
  return Math.max(0, Math.min(16383, sheet.frozenColumns ?? 0));
}
function lines(first: number, last: number): number[] {
  return Array.from({ length: Math.max(0, last - first + 1) }, (_, i) => first + i);
}
function gridWindow(sheet: ViewerSheet, p: CellPosition) {
  const { rows: usualRows, columns: usualColumns, rowSpace } = gridCapacity;
  const frozenRows = frozenRowCount(sheet),
    frozenColumns = frozenColumnCount(sheet);
  let r0 = p.r <= usualRows ? 1 : Math.min(1048577 - usualRows, p.r - 5);
  let c0 = p.c <= usualColumns ? 1 : Math.min(16385 - usualColumns, p.c - 3);
  // Past the frozen rows and columns the window starts after them, and they are drawn ahead of it, as Excel keeps
  // them in view.
  if (r0 > 1) r0 = Math.max(r0, frozenRows + 1);
  if (c0 > 1) c0 = Math.max(c0, frozenColumns + 1);
  const pinnedRows = r0 > 1 ? lines(1, frozenRows) : [];
  const pinnedColumns = c0 > 1 ? lines(1, frozenColumns) : [];
  const pinnedHeight = pinnedRows.reduce((sum, row) => sum + rowHeight(sheet, row), 0);
  // A hidden row keeps its cells only where the selection is, so that the cell can be selected.
  const hiddenSelection = rowIsHidden(sheet, p.r) ? p.r : 0;
  return {
    r0,
    c0,
    rows: windowRows(sheet, r0, usualRows, Math.max(gridRowHeight, rowSpace - pinnedHeight)),
    columns: Math.max(1, usualColumns - pinnedColumns.length),
    hiddenSelection,
    frozenRows: pinnedRows,
    frozenColumns: pinnedColumns,
  };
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
  const { frame, rowsDrawn, columnsDrawn } = windowAround(sheet, point);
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
  if (sheetIsLaidOut()) scrollToPoint(grid, point, !rowsDrawn, !columnsDrawn);
  $('grid').tabIndex = -1;
  showGridRange(frame, sheet);
  return decorateGrid(grid, point, addr, currentGridHighlight());
}
/** The window to draw for a cell: the drawn one's rows and columns where they hold the cell, else ones around it. */
function windowAround(sheet: ViewerSheet, point: CellPosition) {
  const frame = gridWindow(sheet, point);
  const drawn = grid;
  if (sheetIsLaidOut()) {
    // A window past the sheet's start ends with the content; what shows before it is drawn once the sheet has scrolled.
    const last = contentLimit(sheet, point);
    if (frame.r0 > 1) frame.rows = Math.min(frame.rows, last.r - frame.r0 + 1);
    if (frame.c0 > 1) frame.columns = Math.min(frame.columns, last.c - frame.c0 + 1);
  }
  if (!drawn || drawn.sheet !== sheet || !sheetIsLaidOut()) return { frame, rowsDrawn: false, columnsDrawn: false };
  const { r1, r2, c1, c2 } = sheet.merges.find(m => includes(m, point)) ?? {
    r1: point.r,
    r2: point.r,
    c1: point.c,
    c2: point.c,
  };
  const { r0, c0, rows, columns, frozenRows, frozenColumns } = drawn;
  const rowsDrawn = r1 <= frozenRows.length || (r1 < r0 + rows && r2 >= r0);
  const columnsDrawn = c1 <= frozenColumns.length || (c1 < c0 + columns && c2 >= c0);
  if (rowsDrawn) Object.assign(frame, { r0, rows, frozenRows });
  if (columnsDrawn) Object.assign(frame, { c0, columns, frozenColumns });
  return { frame, rowsDrawn, columnsDrawn };
}
/** The window's range, and whether the sheet had too many formatted empty cells to show them all. */
function showGridRange(
  { r0, c0, rows, columns }: Pick<GridFrame, 'r0' | 'c0' | 'rows' | 'columns'>,
  sheet: ViewerSheet,
) {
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
/**
 * The drawn rows or columns in runs: the frozen ones drawn ahead of the window, then the window's. A merged area is
 * drawn in each run it reaches, cut to the run.
 */
interface GridRun {
  first: number;
  last: number;
}
function gridRuns(frozen: readonly number[], first: number, count: number): GridRun[] {
  const window = { first, last: first + count - 1 };
  return frozen.length ? [{ first: 1, last: frozen.length }, window] : [window];
}
function runOf(runs: readonly GridRun[], line: number): GridRun {
  return runs.find(run => run.first <= line && line <= run.last) ?? runs[runs.length - 1]!;
}
function drawnKey(r: number, c: number): number {
  return (r - 1) * 16384 + (c - 1);
}
/** The merge covering each drawn cell, looked up once instead of scanning every merge for every cell. */
function drawnMerges(merges: readonly Bounds[], rowRuns: readonly GridRun[], columnRuns: readonly GridRun[]) {
  const mergeAt = new Map<number, Bounds>();
  for (const m of merges)
    for (const rows of rowRuns)
      for (const columns of columnRuns) {
        if (m.r2 < rows.first || m.r1 > rows.last || m.c2 < columns.first || m.c1 > columns.last) continue;
        for (let r = Math.max(rows.first, m.r1); r <= Math.min(rows.last, m.r2); r++)
          for (let c = Math.max(columns.first, m.c1); c <= Math.min(columns.last, m.c2); c++)
            mergeAt.set(drawnKey(r, c), m);
      }
  return mergeAt;
}
function buildGrid(s: ViewerSheet, frame: GridFrame): GridView {
  const { r0, c0, rows, columns, hiddenSelection } = frame;
  const rN = r0 + rows - 1;
  const table = $('grid'),
    scroll = $('sheet-scroll');
  const rowRuns = gridRuns(frame.frozenRows, r0, rows);
  const columnRuns = gridRuns(frame.frozenColumns, c0, columns);
  const drawnColumns = [...frame.frozenColumns, ...lines(c0, c0 + columns - 1)];
  const mergeAt = drawnMerges(s.merges, rowRuns, columnRuns);
  const frozenRows = frozenRowCount(s),
    frozenColumns = frozenColumnCount(s);
  const pinned: PinnedElement[] = [];
  describeGrid(table);
  const { columns: colgroup, head, columnHeads } = renderColumnHeaders(s, drawnColumns, table, scroll);
  for (const [column, th] of columnHeads) if (column <= frozenColumns) pinned.push({ element: th, row: 0, column });
  const body = el('tbody');
  const cells: GridCell[] = [];
  const rowHeads = new Map<number, HTMLElement>();
  for (const i of [...frame.frozenRows, ...lines(r0, rN)]) {
    const rowRun = runOf(rowRuns, i);
    const tr = el('tr');
    applyRowHeight(tr, rowHeight(s, i));
    const th = el('th', String(i));
    th.scope = 'row';
    th.setAttribute('aria-rowindex', String(i + 1));
    th.setAttribute('aria-colindex', '1');
    rowHeads.set(i, th);
    if (i <= frozenRows) pinned.push({ element: th, row: i, column: 0 });
    tr.setAttribute('aria-rowindex', String(i + 1));
    tr.append(th);
    // A hidden row draws only the merged areas that start in it and the selected cell.
    const bare = i !== hiddenSelection && rowIsHidden(s, i);
    for (const j of drawnColumns) {
      const columnRun = runOf(columnRuns, j);
      const m = mergeAt.get(drawnKey(i, j));
      // A merged area is drawn once in each run it reaches, from its first cell there.
      if (m && (i !== Math.max(rowRun.first, m.r1) || j !== Math.max(columnRun.first, m.c1))) continue;
      if (bare && !m) continue;
      const gridCell = gridCellAt(s.name, i, j, m);
      gridCell.look = cellLookAt(s, gridCell);
      applyCellLook(gridCell.button, gridCell.look);
      cells.push(gridCell);
      const td = gridCellElement(gridCell, rowRun.last, columnRun.last);
      const stays = { row: i <= frozenRows ? i : 0, column: j <= frozenColumns ? j : 0 };
      if (stays.row || stays.column) pinned.push({ element: td, ...stays });
      // A hidden column has no width, so its borders would show as stray lines.
      if (!columnIsHidden(s, j)) applyCellBorders(td, gridCell.look);
      tr.append(td);
    }
    body.append(tr);
  }
  table.replaceChildren(colgroup, head, body);
  const view: GridView = {
    sheet: s,
    r0,
    c0,
    rows,
    columns,
    hiddenSelection,
    cells,
    rowHeads,
    columnHeads,
    frozenRows: frame.frozenRows,
    frozenColumns: frame.frozenColumns,
    mergeAt,
    pinned,
  };
  applyGridSpill(view);
  pinFrozenPanes(view);
  placeGrid(view);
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
  drawn: readonly number[],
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
    for (const column of drawn) total += width(column);
    table.style.width = total + 'px';
  };
  for (const column of drawn) {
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
      if (grid) {
        applyGridSpill(grid);
        pinFrozenPanes(grid);
        placeGrid(grid);
      }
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
  if (sheetIsLaidOut() && grid?.sheet === sheet) {
    // The sheet stays where it was scrolled to, even away from the selection: a scroll bar coming or going resizes it.
    gridCapacity = capacity;
    coverVisibleCells();
    return;
  }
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

/**
 * Keeps the frozen rows and columns in view while the sheet scrolls, as Excel does: each stays below the column
 * headings and the frozen rows above it, and right of the row headings and the frozen columns before it. The last
 * frozen row and column draw Excel's line.
 */
function pinFrozenPanes(view: GridView) {
  const rows = frozenRowCount(view.sheet),
    columns = frozenColumnCount(view.sheet);
  const top = (row: number) => {
    let offset = gridRowHeight;
    for (let r = 1; r < row; r++) offset += rowHeight(view.sheet, r);
    return offset;
  };
  const left = (column: number) => {
    let offset = rowHeadingWidth;
    for (let c = 1; c < column; c++) offset += columnWidth(view.sheet, c);
    return offset;
  };
  for (const { element, row, column } of view.pinned) {
    const kind = row && column ? 'both' : row ? 'row' : 'column';
    element.setAttribute('data-frozen', kind);
    if (row) element.style.top = top(row) + 'px';
    if (column) element.style.left = left(column) + 'px';
    // A merged area ends where its last row or column does.
    const span = element as HTMLTableCellElement;
    const lastRow = row && Math.min(rows, row + (span.rowSpan || 1) - 1) === rows;
    const lastColumn = column && Math.min(columns, column + (span.colSpan || 1) - 1) === columns;
    const edges = [lastRow ? 'bottom' : '', lastColumn ? 'right' : ''].filter(Boolean).join(' ');
    if (edges) element.setAttribute('data-frozen-edge', edges);
    else element.removeAttribute('data-frozen-edge');
  }
}
/** The space the frozen rows and columns cover at the top and left, which a cell scrolled into view must clear. */
function frozenInset(button: HTMLElement): { top: number; left: number } {
  const view = grid;
  const gridCell = view?.cells.find(c => c.button === button);
  if (!view || !gridCell) return { top: 0, left: 0 };
  const rows = frozenRowCount(view.sheet),
    columns = frozenColumnCount(view.sheet);
  let top = 0,
    left = 0;
  if (gridCell.r > rows) for (let r = 1; r <= rows; r++) top += rowHeight(view.sheet, r);
  if (gridCell.c > columns) for (let c = 1; c <= columns; c++) left += columnWidth(view.sheet, c);
  return { top, left };
}
