'use strict';
// Scrolling the whole sheet: only a window of cells is drawn, at the place it has on the sheet, and it follows the
// scroll position. Pixel positions count from the first row or column, without the headings.

/** How far past the visible area the window reaches on each side, so that small scrolls draw nothing. */
const windowMargin = 280;
/** The most columns a scrolled window holds, to keep the table's size bounded where columns are narrow. */
const maximumGridColumns = 200;

/** Rows or columns to draw: the first one and how many. */
interface LineWindow {
  first: number;
  count: number;
}

const rowExtraCache = new WeakMap<ViewerSheet, number[]>();
/** For each run of rows with its own height, how much the runs before it add to rows of the usual height. */
function rowExtras(sheet: ViewerSheet): number[] {
  let extras = rowExtraCache.get(sheet);
  if (!extras) {
    let sum = 0;
    extras = sheet.rowHeightRanges.map(range => {
      const before = sum;
      sum += (range.lastRow - range.firstRow + 1) * (range.height - gridRowHeight);
      return before;
    });
    rowExtraCache.set(sheet, extras);
  }
  return extras;
}
/** Where the row starts. */
function rowTop(sheet: ViewerSheet, row: number): number {
  const ranges = sheet.rowHeightRanges;
  let low = 0,
    high = ranges.length;
  while (low < high) {
    const middle = Math.floor((low + high) / 2);
    if (ranges[middle]!.firstRow < row) low = middle + 1;
    else high = middle;
  }
  const usual = (row - 1) * gridRowHeight;
  const range = ranges[low - 1];
  if (!range) return usual;
  const rows = Math.min(row - 1, range.lastRow) - range.firstRow + 1;
  return usual + rowExtras(sheet)[low - 1]! + rows * (range.height - gridRowHeight);
}
/** The row showing at the position. */
function rowAt(sheet: ViewerSheet, top: number): number {
  let low = 1,
    high = 1048576;
  while (low < high) {
    const middle = Math.ceil((low + high) / 2);
    if (rowTop(sheet, middle) <= top) low = middle;
    else high = middle - 1;
  }
  return low;
}
/** Where the column starts. */
function columnLeft(sheet: ViewerSheet, column: number): number {
  let left = 0;
  for (let c = 1; c < column; c++) left += columnWidth(sheet, c);
  return left;
}
/** The column showing at the position. */
function columnAt(sheet: ViewerSheet, left: number): number {
  let column = 1;
  for (let next = columnWidth(sheet, 1); next <= left && column < 16384; next += columnWidth(sheet, column)) column++;
  return column;
}

const sheetExtentCache = new WeakMap<ViewerSheet, CellPosition>();
/** The last row and column holding anything drawn, formatting included. */
function sheetExtent(sheet: ViewerSheet): { r: number; c: number } {
  let extent = sheetExtentCache.get(sheet);
  if (!extent) {
    let r = 1,
      c = 1;
    for (const address of sheet.map.keys()) {
      const point = pt(address);
      if (!point) continue;
      r = Math.max(r, point.r);
      c = Math.max(c, point.c);
    }
    for (const merge of sheet.merges)
      if (sheet.map.has(a1(merge.r1, merge.c1))) {
        r = Math.max(r, merge.r2);
        c = Math.max(c, merge.c2);
      }
    extent = { r, c, addr: a1(r, c) };
    sheetExtentCache.set(sheet, extent);
  }
  return extent;
}

/** How far moves from the cell may go: to the last row and column with content, or the cell's own if past them. */
function contentLimit(sheet: ViewerSheet, point: { r: number; c: number }) {
  const extent = sheetExtent(sheet);
  return { r: Math.max(extent.r, point.r), c: Math.max(extent.c, point.c) };
}

/** Places the drawn window where it belongs on the sheet, and lets the sheet scroll to its last row and column. */
function placeGrid(view: GridView) {
  const { sheet, r0, c0, rows, columns, frozenRows, frozenColumns } = view;
  const table = $('grid'),
    extent = sheetExtent(sheet);
  // The frozen rows and columns are drawn ahead of the window and take their space from what comes before it.
  table.style.marginTop = rowTop(sheet, r0) - rowTop(sheet, frozenRows.length + 1) + 'px';
  table.style.marginLeft = columnLeft(sheet, c0) - columnLeft(sheet, frozenColumns.length + 1) + 'px';
  const end = r0 + rows;
  const below = Math.max(0, rowTop(sheet, extent.r + 1) - rowTop(sheet, end));
  const space = $('sheet-extent');
  // One pixel overlaps the table, so that the element has a height and its width counts.
  space.style.height = below + 1 + 'px';
  space.style.width = rowHeadingWidth + columnLeft(sheet, Math.max(extent.c + 1, c0 + columns)) + 'px';
}

/** The rows or columns that show, and how to turn positions into them. */
interface VisibleLines {
  /** The position of the first pixel right after the frozen ones, and of the last one. */
  from: number;
  to: number;
  frozen: number;
  /** The last row or column of the sheet. */
  extent: number;
  /** The most rows or columns to draw, hidden ones included. */
  limit: number;
  at(position: number): number;
}
function visibleRows(sheet: ViewerSheet): VisibleLines {
  const scroll = $('sheet-scroll'),
    frozen = frozenRowCount(sheet);
  return {
    from: scroll.scrollTop + rowTop(sheet, frozen + 1),
    to: scroll.scrollTop + scroll.clientHeight - gridRowHeight,
    frozen,
    extent: sheetExtent(sheet).r,
    limit: maximumWindowRows,
    at: position => rowAt(sheet, position),
  };
}
function visibleColumns(sheet: ViewerSheet): VisibleLines {
  const scroll = $('sheet-scroll'),
    frozen = frozenColumnCount(sheet);
  return {
    from: scroll.scrollLeft + columnLeft(sheet, frozen + 1),
    to: scroll.scrollLeft + scroll.clientWidth - rowHeadingWidth,
    frozen,
    extent: sheetExtent(sheet).c,
    limit: maximumGridColumns,
    at: position => columnAt(sheet, position),
  };
}
/** The last row or column showing whole, at least the first one showing. */
function lastWholeLine(lines: VisibleLines): number {
  return Math.max(lines.at(lines.from), lines.at(lines.to) - 1);
}
/**
 * The window to draw for what shows: the drawn one while it covers that, otherwise one reaching past it on each side.
 * Below the sheet's end it stops at the last whole row, or scrolling to the end would make the sheet ever longer.
 */
function windowFor(lines: VisibleLines, drawn: LineWindow): LineWindow {
  const first = lines.at(lines.from),
    end = Math.max(lines.extent, lastWholeLine(lines)),
    last = Math.min(end, lines.at(Math.max(lines.from, lines.to - 1)));
  const covers = (drawn.first === 1 || drawn.first <= first) && drawn.first + drawn.count - 1 >= last;
  if (covers) return drawn;
  let start = lines.at(Math.max(0, lines.from - windowMargin));
  // Close to the frozen ones the window starts at the sheet's first row or column and holds them itself.
  if (start <= lines.frozen + 1) start = 1;
  const stop = Math.max(last, Math.min(end, lines.at(lines.to + windowMargin)));
  return { first: start, count: Math.min(lines.limit, stop - start + 1) };
}

/** Whether the sheet is laid out, so that its scroll position says what shows. */
function sheetIsLaidOut(): boolean {
  return $('sheet-scroll').clientHeight > 0;
}

/**
 * Draws the cells that show after a scroll or a change of size, if the window does not hold them. Returns the selected
 * cell's button when it is drawn.
 */
function coverVisibleCells(): HTMLButtonElement | null {
  const view = grid,
    point = nav.current && pt(nav.current.addr);
  if (!view || !point || !nav.current || !sheetIsLaidOut() || formulaListIsOpen()) return null;
  const { sheet } = view;
  const rows = windowFor(visibleRows(sheet), { first: view.r0, count: view.rows });
  const columns = windowFor(visibleColumns(sheet), { first: view.c0, count: view.columns });
  if (
    rows.first !== view.r0 ||
    rows.count !== view.rows ||
    columns.first !== view.c0 ||
    columns.count !== view.columns
  ) {
    const table = $('grid');
    const focused = table.contains(document.activeElement);
    grid = buildGrid(sheet, {
      r0: rows.first,
      rows: rows.count,
      c0: columns.first,
      columns: columns.count,
      hiddenSelection: view.hiddenSelection,
      frozenRows: rows.first > 1 ? lines(1, frozenRowCount(sheet)) : [],
      frozenColumns: columns.first > 1 ? lines(1, frozenColumnCount(sheet)) : [],
    });
    const selection = decorateGrid(grid, point, nav.current.addr, currentGridHighlight());
    // Without the selected cell the table takes the focus, so that the keys go on from the selection.
    table.tabIndex = selection ? -1 : 0;
    if (focused) (selection ?? table).focus({ preventScroll: true });
  }
  showVisibleRange(sheet);
  return $('grid').querySelector<HTMLButtonElement>('.cell[tabindex="0"]');
}
/** The range on screen, in the status line. */
function showVisibleRange(sheet: ViewerSheet) {
  const scroll = $('sheet-scroll'),
    rows = visibleRows(sheet),
    columns = visibleColumns(sheet);
  const r0 = scroll.scrollTop > 0 ? rows.at(rows.from) : 1,
    c0 = scroll.scrollLeft > 0 ? columns.at(columns.from) : 1;
  showGridRange({ r0, c0, rows: lastWholeLine(rows) - r0 + 1, columns: lastWholeLine(columns) - c0 + 1 }, sheet);
}
/**
 * How far to scroll to a row or column that was not drawn. One within two screens of what shows, such as the next one for
 * an arrow key or a page for PgDn, only just comes into view, so that the sheet does not leap; null for one further away.
 */
function shortScroll(shown: VisibleLines, start: number, end: number): number | null {
  const screen = shown.to - shown.from;
  const distance = start < shown.from ? start - shown.from : Math.max(0, Math.min(end - shown.to, start - shown.from));
  return Math.abs(distance) <= 2 * screen ? distance : null;
}
/** Scrolls to the cell on the sides given, where it was not drawn: just into view, or to its window's start if far. */
function scrollToPoint(view: GridView, point: CellPosition, vertical: boolean, horizontal: boolean) {
  const { sheet, r0, c0, frozenRows, frozenColumns } = view;
  const scroll = $('sheet-scroll');
  if (vertical) {
    const near = shortScroll(visibleRows(sheet), rowTop(sheet, point.r), rowTop(sheet, point.r + 1));
    scroll.scrollTop =
      near === null ? rowTop(sheet, r0) - rowTop(sheet, frozenRows.length + 1) : scroll.scrollTop + near;
  }
  if (horizontal) {
    const near = shortScroll(visibleColumns(sheet), columnLeft(sheet, point.c), columnLeft(sheet, point.c + 1));
    scroll.scrollLeft =
      near === null ? columnLeft(sheet, c0) - columnLeft(sheet, frozenColumns.length + 1) : scroll.scrollLeft + near;
  }
}
$('sheet-scroll').addEventListener('scroll', () => {
  // A new table would drop the column's handle while it is dragged.
  if (!$('sheet-scroll').classList.contains('resizing')) coverVisibleCells();
});
