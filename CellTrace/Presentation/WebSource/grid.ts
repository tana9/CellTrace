'use strict';
// The sheet grid: which cells fit on screen, creating the table and redecorating it in place.

// ---- Sheet grid -----------------------------------------------------------------------------

interface GridCell {
  button: HTMLButtonElement;
  r: number;
  c: number;
  label: string;
  merge?: Bounds;
  item?: CellDto;
  title: string;
}
interface GridView {
  sheet: ViewerSheet;
  r0: number;
  c0: number;
  rows: number;
  columns: number;
  cells: GridCell[];
  rowHeads: Map<number, HTMLElement>;
  columnHeads: Map<number, HTMLElement>;
}
let gridCapacity = { rows: 22, columns: 10 };
// The cells on screen. Moving inside the same window only redecorates them instead of rebuilding the table.
let grid: GridView | null = null;

function getGridCapacity(columnWidth = defaultColumnWidth) {
  const scroll = $('sheet-scroll');
  const height = book.reportMode
    ? document.documentElement.clientHeight - 235
    : typeof getComputedStyle === 'function'
      ? parseFloat(getComputedStyle(scroll).maxHeight)
      : NaN;
  // Keep the usual window at 22 × 10; show more cells when there is space without making the DOM unbounded.
  return {
    rows: Number.isFinite(height) ? Math.min(60, Math.max(22, Math.ceil((height - 28) / 28))) : 22,
    columns: Math.min(32, Math.max(10, Math.ceil((scroll.clientWidth - rowHeadingWidth) / columnWidth) || 10)),
  };
}
function gridWindow(p: CellPosition) {
  const { rows, columns } = gridCapacity;
  const r0 = p.r <= rows ? 1 : Math.min(1048577 - rows, p.r - 5);
  const c0 = p.c <= columns ? 1 : Math.min(16385 - columns, p.c - 3);
  return { r0, c0, rows, columns };
}
function drawCurrentGrid(sheet: ViewerSheet, point: CellPosition) {
  gridCapacity = getGridCapacity(sheet.defaultColumnWidthPx);
  const { addr } = here();
  const frame = gridWindow(point);
  if (
    !grid ||
    grid.sheet !== sheet ||
    grid.r0 !== frame.r0 ||
    grid.c0 !== frame.c0 ||
    grid.rows !== frame.rows ||
    grid.columns !== frame.columns
  )
    grid = buildGrid(sheet, frame);
  showGridRange(frame);
  return decorateGrid(grid, point, addr, currentGridHighlight());
}
function showGridRange({ r0, c0, rows, columns }: GridFrame) {
  $('status').textContent = '表示範囲 ' + a1(r0, c0) + '〜' + a1(r0 + rows - 1, c0 + columns - 1);
}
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
  const { r0, c0, rows, columns } = frame;
  const rN = r0 + rows - 1,
    cN = c0 + columns - 1;
  const table = $('grid'),
    scroll = $('sheet-scroll');
  const mergeAt = mergesInWindow(s.merges, frame);
  const { columns: colgroup, head, columnHeads } = renderColumnHeaders(s, c0, cN, table, scroll);
  const body = el('tbody');
  const cells: GridCell[] = [];
  const rowHeads = new Map<number, HTMLElement>();
  for (let i = r0; i <= rN; i++) {
    const tr = el('tr');
    const th = el('th', String(i));
    th.scope = 'row';
    th.setAttribute('aria-rowindex', String(i + 1));
    th.setAttribute('aria-colindex', '1');
    rowHeads.set(i, th);
    tr.setAttribute('aria-rowindex', String(i + 1));
    tr.append(th);
    for (let j = c0; j <= cN; j++) {
      const m = mergeAt[(i - r0) * columns + (j - c0)];
      // A merged area is drawn once, from its first cell inside the window.
      if (m && (i !== Math.max(r0, m.r1) || j !== Math.max(c0, m.c1))) continue;
      const gridCell = gridCellAt(s.name, i, j, m);
      cells.push(gridCell);
      tr.append(gridCellElement(gridCell, rN, cN));
    }
    body.append(tr);
  }
  table.replaceChildren(colgroup, head, body);
  return { sheet: s, r0, c0, rows, columns, cells, rowHeads, columnHeads };
}

// The cell drawn at row r, column c; a merged area shows its top-left cell.
function gridCellAt(sheet: string, r: number, c: number, merge: Bounds | undefined): GridCell {
  const label = merge ? a1(merge.r1, merge.c1) : a1(r, c),
    item = cell(sheet, label);
  return {
    button: button(item ? display(item) : '', () => go(state(sheet, label), { focusGrid: true, record: false })),
    r,
    c,
    label,
    merge,
    item,
    title: cellName(sheet, label) + (item ? ': ' + display(item) : ''),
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
// Selection, highlight and review marks: everything that changes when the user moves within the window.
function decorateGrid(
  view: GridView,
  p: CellPosition,
  addr: string,
  highlight: GridHighlight,
): HTMLButtonElement | null {
  let selection: HTMLButtonElement | null = null;
  for (const gridCell of view.cells) {
    const b = gridCell.button;
    const selected = gridCell.label === addr || Boolean(gridCell.merge && includes(gridCell.merge, p));
    const { className, text } = cellDecoration(view.sheet, gridCell, selected, highlight);
    b.className = className;
    b.title = text;
    b.setAttribute('aria-label', text);
    b.tabIndex = selected ? 0 : -1;
    b.setAttribute('aria-selected', String(selected));
    if (selected) selection = b;
  }
  for (const [row, th] of view.rowHeads) th.className = row === p.r ? 'active-head' : '';
  for (const [column, th] of view.columnHeads) {
    th.className = [column === p.c ? 'active-head' : '', columnIsHidden(view.sheet, column) ? 'column-hidden' : '']
      .filter(Boolean)
      .join(' ');
  }
  return selection;
}
/** A cell's classes and tooltip; the tooltip becomes its label when it says more than the address and value. */
function cellDecoration(sheet: ViewerSheet, gridCell: GridCell, selected: boolean, highlight: GridHighlight) {
  const { r, c, label, merge, item, title } = gridCell;
  const highlighted = isHighlightedCell(r, c, merge, highlight.sources, nav.emphasis);
  const dependent = isHighlightedCell(r, c, merge, highlight.dependents, null);
  let className =
    'cell' +
    (item?.valueType === 'Number' ? ' number' : '') +
    (selected ? ' selected' : '') +
    (highlighted ? ' ref' : '') +
    (dependent ? ' dependent' : '');
  let text = title;
  if (item?.annotations?.length) {
    className += ' has-annotation';
    text += '（メモ・コメントあり）';
  }
  if (review.enabled && sheet.reviewByAddress.has(label)) {
    className += ' needs-review';
    text += '（数式の要確認候補）';
  }
  if (highlighted) {
    text += highlightShown.sources ? '（参照元または移動先の範囲）' : '（移動先の範囲）';
  }
  if (dependent) {
    text += '（影響先）';
  }
  return { className, text };
}
function renderColumnHeaders(
  sheet: ViewerSheet,
  first: number,
  last: number,
  table: HTMLTableElement,
  scroll: HTMLElement,
) {
  const columns = el('colgroup'),
    gutter = el('col');
  table.setAttribute('role', 'grid');
  table.setAttribute('aria-rowcount', '1048577');
  table.setAttribute('aria-colcount', '16385');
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
  const initialWidth = (column: number) => {
    const range = columnWidthRange(sheet, column);
    return range?.isHidden ? 0 : (range?.width ?? sheet.defaultColumnWidthPx);
  };
  const width = (column: number) => sheet.widths.get(column) ?? initialWidth(column);
  const updateGridWidth = () => {
    let total = rowHeadingWidth;
    for (let column = first; column <= last; column++) total += width(column);
    table.style.width = total + 'px';
  };
  for (let column = first; column <= last; column++) {
    const col = el('col'),
      th = el('th', ab(column)),
      handle = el('span');
    if (initialWidth(column) === 0) th.className = 'column-hidden';
    col.style.width = width(column) + 'px';
    columns.append(col);
    th.scope = 'col';
    th.setAttribute('aria-colindex', String(column + 1));
    columnHeads.set(column, th);
    handle.className = 'column-resizer';
    handle.title = ab(column) + '列の幅を調整（左右矢印キーで変更、Homeまたはダブルクリックでリセット）';
    attachColumnResizer(
      handle,
      () => width(column),
      pixels => {
        sheet.widths.set(column, pixels);
        col.style.width = pixels + 'px';
        const active = pt(here().addr)?.c === column;
        th.className = [active ? 'active-head' : '', pixels === 0 ? 'column-hidden' : ''].filter(Boolean).join(' ');
        updateGridWidth();
      },
      scroll,
      initialWidth(column),
      ab(column),
    );
    th.append(handle);
    top.append(th);
  }
  head.append(top);
  updateGridWidth();
  return { columns, head, columnHeads };
}
function columnIsHidden(sheet: ViewerSheet, column: number) {
  const range = columnWidthRange(sheet, column);
  const initialWidth = range?.isHidden ? 0 : (range?.width ?? sheet.defaultColumnWidthPx);
  return (sheet.widths.get(column) ?? initialWidth) === 0;
}
function columnWidthRange(sheet: ViewerSheet, column: number): ColumnWidthRange | undefined {
  let low = 0,
    high = sheet.columnWidthRanges.length - 1;
  while (low <= high) {
    const middle = Math.floor((low + high) / 2);
    const range = sheet.columnWidthRanges[middle];
    if (column < range.firstColumn) high = middle - 1;
    else if (column > range.lastColumn) low = middle + 1;
    else return range;
  }
  return undefined;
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
$('grid').addEventListener('keydown', e => {
  if (isCopyShortcut(e)) {
    e.preventDefault();
    void copySelectedCell('value');
    return;
  }
  if (!(e.target instanceof HTMLElement) || !e.target.classList.contains('cell') || e.altKey || e.metaKey || e.shiftKey)
    return;
  if (!isGridMoveKey(e)) return;
  e.preventDefault();
  const { sheet: name, addr } = here();
  const sheet = book.sheets.get(norm(name));
  const point = pt(addr);
  if (!point || !sheet) return;
  const address = gridKeyTarget(e, point, sheet);
  if (address && address !== selectionAddress(addr, sheet.merges))
    go(state(name, address), { focusGrid: true, record: false });
});
/** Arrows, Home, Ctrl+End and PgUp/PgDn move in the grid. */
function isGridMoveKey(e: KeyboardEvent) {
  // Ctrl+PgUp/PgDn switch sheets elsewhere; End alone is Excel's end mode, which is not supported.
  const page = e.key === 'PageUp' || e.key === 'PageDown';
  return arrowSteps.has(e.key) || e.key === 'Home' || (e.key === 'End' && e.ctrlKey) || (page && !e.ctrlKey);
}
/** Where a move key takes the selection from the given cell. */
function gridKeyTarget(e: KeyboardEvent, point: CellPosition, sheet: ViewerSheet) {
  const step = arrowSteps.get(e.key);
  return step && !e.ctrlKey
    ? nextGridAddress(point, step, sheet.merges)
    : keyboardTargetAddress(e.key, e.ctrlKey, point, sheet, gridCapacity.rows);
}
function isHighlightedCell(
  r: number,
  c: number,
  merge: Bounds | undefined,
  refs: readonly Bounds[],
  jumpedRange: Bounds | null,
) {
  const bounds = merge ?? { r1: r, r2: r, c1: c, c2: c };
  const intersects = (range: Bounds) =>
    range.r1 <= bounds.r2 && range.r2 >= bounds.r1 && range.c1 <= bounds.c2 && range.c2 >= bounds.c1;
  return Boolean(jumpedRange && intersects(jumpedRange)) || refs.some(intersects);
}
