'use strict';
// The keyboard in the grid, as in Excel: arrows, Ctrl+arrows, Home, Ctrl+End, PgUp/PgDn, Enter and Tab move the
// selection, passing over hidden rows and columns; Ctrl+[ and Ctrl+] go to a source or a dependent; Ctrl+C copies the
// shown value; F6 moves to the cell's details.

type GridStep = readonly [number, number];
const arrowSteps = new Map<string, GridStep>([
  ['ArrowUp', [-1, 0]],
  ['ArrowDown', [1, 0]],
  ['ArrowLeft', [0, -1]],
  ['ArrowRight', [0, 1]],
]);
/** Enter goes down and Tab right, as in Excel; with Shift, up and left. */
function enterTabStep(e: KeyboardEvent): GridStep | null {
  if (e.ctrlKey) return null;
  if (e.key === 'Enter') return e.shiftKey ? [-1, 0] : [1, 0];
  if (e.key === 'Tab') return e.shiftKey ? [0, -1] : [0, 1];
  return null;
}

/** Which rows and columns are hidden on screen; moves pass over them, as in Excel. */
interface HiddenLines {
  readonly row: (row: number) => boolean;
  readonly column: (column: number) => boolean;
}
const noHiddenLines: HiddenLines = { row: () => false, column: () => false };

/** The next cell in the step's direction, passing over hidden rows and columns; null at the sheet's edge. */
function nextGridAddress(
  point: CellPosition,
  step: GridStep,
  merges: readonly Bounds[],
  hidden: HiddenLines = noHiddenLines,
): string | null {
  const [dr, dc] = step;
  const from = merges.find(range => includes(range, point));
  let r = (dr < 0 ? (from?.r1 ?? point.r) : dr > 0 ? (from?.r2 ?? point.r) : point.r) + dr;
  let c = (dc < 0 ? (from?.c1 ?? point.c) : dc > 0 ? (from?.c2 ?? point.c) : point.c) + dc;
  // A merged area reaching into a hidden line still shows, so only a plain hidden cell is passed over.
  const passOver = () => !merges.some(range => includes(range, { r, c }));
  while (dc !== 0 && c >= 1 && c <= 16384 && hidden.column(c) && passOver()) c += dc;
  while (dr !== 0 && r >= 1 && r <= 1048576 && hidden.row(r) && passOver()) r += dr;
  if (r < 1 || r > 1048576 || c < 1 || c > 16384) return null;
  const to = merges.find(range => includes(range, { r, c }));
  return to ? a1(to.r1, to.c1) : a1(r, c);
}
/** The first column from the given one, in the given direction, that is not hidden; the column itself if all are. */
function visibleColumn(column: number, direction: 1 | -1, hidden: HiddenLines): number {
  return visibleLine(column, direction, hidden.column, 16384);
}
/** The first row from the given one, in the given direction, that is not hidden; the row itself if all are. */
function visibleRow(row: number, direction: 1 | -1, hidden: HiddenLines): number {
  return visibleLine(row, direction, hidden.row, 1048576);
}
function visibleLine(line: number, direction: 1 | -1, isHidden: (line: number) => boolean, last: number): number {
  for (let n = line; n >= 1 && n <= last; n += direction) if (!isHidden(n)) return n;
  return line;
}

/** A screen of rows for PgUp and PgDn: its height in pixels, and each row's. */
interface GridPage {
  space: number;
  height(row: number): number;
}
interface KeyboardSheet {
  readonly map: ReadonlyMap<string, CellDto>;
  readonly merges: readonly Bounds[];
}

/** A cell counts as filled when it has a formula or a saved value; formatting alone does not. */
function isFilledCell(sheet: KeyboardSheet, address: string): boolean {
  const cell = sheet.map.get(address);
  return !!cell && (cell.formula != null || (cell.valueState !== 'blank' && (cell.value ?? '') !== ''));
}

const usedBoundsCache = new WeakMap<KeyboardSheet, Bounds | null>();
/** The rectangle from A1 to the last filled row and column, like Excel's Ctrl+End. */
function usedBounds(sheet: KeyboardSheet): Bounds | null {
  if (usedBoundsCache.has(sheet)) return usedBoundsCache.get(sheet) ?? null;
  let r2 = 0,
    c2 = 0;
  for (const address of sheet.map.keys()) {
    const point = isFilledCell(sheet, address) ? pt(address) : null;
    if (!point) continue;
    const merge = sheet.merges.find(range => includes(range, point));
    r2 = Math.max(r2, merge?.r2 ?? point.r);
    c2 = Math.max(c2, merge?.c2 ?? point.c);
  }
  const bounds = r2 ? { r1: 1, c1: 1, r2, c2 } : null;
  usedBoundsCache.set(sheet, bounds);
  return bounds;
}

/**
 * Ctrl+arrow as in Excel: from a filled cell with a filled neighbour, go to the end of that run;
 * otherwise go to the next filled cell. With nothing filled ahead, stop at the edge of the used range,
 * or at the sheet's edge when already past it.
 */
function dataEdgeAddress(
  point: CellPosition,
  step: GridStep,
  sheet: KeyboardSheet,
  hidden: HiddenLines = noHiddenLines,
): string | null {
  const next = (from: string) => {
    const p = pt(from);
    return p ? nextGridAddress(p, step, sheet.merges, hidden) : null;
  };
  const start = selectionAddress(point.addr, sheet.merges);
  const candidate = next(start);
  if (!candidate) return null;
  if (isFilledCell(sheet, start) && isFilledCell(sheet, candidate)) return runEndAddress(candidate, next, sheet);
  return nextFilledAddress(candidate, step, next, sheet) ?? emptyEdgeAddress(point, step, sheet, hidden);
}

/** The last filled cell of the run that starts at the given one. */
function runEndAddress(from: string, next: (from: string) => string | null, sheet: KeyboardSheet): string {
  let candidate = from;
  for (let after = next(candidate); after && isFilledCell(sheet, after); after = next(candidate)) candidate = after;
  return candidate;
}

/** The first filled cell ahead within the used range, the sheet's edge if reached first, or null when none. */
function nextFilledAddress(
  from: string,
  step: GridStep,
  next: (from: string) => string | null,
  sheet: KeyboardSheet,
): string | null {
  const used = usedBounds(sheet);
  const [dr, dc] = step;
  const pastUsed = (address: string) => {
    const p = pt(address);
    return !p || !used || (dr > 0 && p.r > used.r2) || (dc > 0 && p.c > used.c2);
  };
  let candidate = from;
  while (!pastUsed(candidate)) {
    if (isFilledCell(sheet, candidate)) return candidate;
    const after = next(candidate);
    if (!after) return candidate;
    candidate = after;
  }
  return null;
}

/** Nothing filled ahead: the used range's edge if it is still ahead, else the sheet's edge. */
function emptyEdgeAddress(point: CellPosition, step: GridStep, sheet: KeyboardSheet, hidden: HiddenLines): string {
  const used = usedBounds(sheet);
  const [dr, dc] = step;
  const usedEdge = used && (dr > 0 ? used.r2 > point.r : used.c2 > point.c);
  const row = dr > 0 ? visibleRow(usedEdge ? used.r2 : 1048576, -1, hidden) : point.r;
  const column = dc > 0 ? visibleColumn(usedEdge ? used.c2 : 16384, -1, hidden) : point.c;
  return selectionAddress(a1(row, column), sheet.merges);
}

/**
 * PgUp or PgDn: as many rows as fit in a screen by their heights, at least one, passing over hidden ones and
 * stopping at the sheet's first or last row.
 */
function pageAddress(
  point: CellPosition,
  direction: 1 | -1,
  page: GridPage,
  sheet: KeyboardSheet,
  hidden: HiddenLines,
) {
  let row = point.r;
  for (let moved = 0, used = 0; ;) {
    let next = row + direction;
    while (next >= 1 && next <= 1048576 && hidden.row(next)) next += direction;
    if (next < 1 || next > 1048576) break;
    used += page.height(next);
    if (moved > 0 && used > page.space) break;
    row = next;
    moved++;
  }
  row = hidden.row(row) ? visibleRow(row, direction === 1 ? -1 : 1, hidden) : row;
  return selectionAddress(a1(row, point.c), sheet.merges);
}

/** The cell that Home, Ctrl+Home, Ctrl+End, PgUp, PgDn or Ctrl+arrow moves to, or null for other keys. */
function keyboardTargetAddress(
  key: string,
  ctrl: boolean,
  point: CellPosition,
  sheet: KeyboardSheet,
  page: GridPage,
  hidden: HiddenLines = noHiddenLines,
): string | null {
  const at = (r: number, c: number) =>
    selectionAddress(ab(Math.min(16384, Math.max(1, c))) + Math.min(1048576, Math.max(1, r)), sheet.merges);
  const first = visibleColumn(1, 1, hidden);
  if (key === 'Home') return ctrl ? at(visibleRow(1, 1, hidden), first) : at(point.r, first);
  if (key === 'End' && ctrl) {
    const used = usedBounds(sheet);
    return used
      ? at(visibleRow(used.r2, -1, hidden), visibleColumn(used.c2, -1, hidden))
      : at(visibleRow(1, 1, hidden), first);
  }
  if ((key === 'PageUp' || key === 'PageDown') && !ctrl)
    return pageAddress(point, key === 'PageUp' ? -1 : 1, page, sheet, hidden);
  const step = arrowSteps.get(key);
  return step && ctrl ? dataEdgeAddress(point, step, sheet, hidden) : null;
}

$('grid').addEventListener('keydown', e => {
  if (isCopyShortcut(e)) {
    e.preventDefault();
    void copySelectedCell('value');
    return;
  }
  // The table itself has the focus while the selected cell is scrolled out of the drawn window.
  if (!(e.target instanceof HTMLElement) || e.altKey || e.metaKey) return;
  if (e.target !== $('grid') && !e.target.classList.contains('cell')) return;
  if (e.key === 'Escape' && !e.shiftKey) {
    if (clearRangeSelection()) e.preventDefault();
    return;
  }
  if (e.ctrlKey && !e.shiftKey && (e.key === '[' || e.key === ']')) {
    e.preventDefault();
    goToNeighbour(e.key === ']');
    return;
  }
  if (e.key === 'F6' && !e.ctrlKey) {
    // Tab moves on the sheet as in Excel, so F6 is the way out to the details, as it moves between panes there.
    e.preventDefault();
    $('detail-title').focus();
    return;
  }
  const enterTab = enterTabStep(e);
  if (!enterTab && !isGridMoveKey(e)) return;
  e.preventDefault();
  const { sheet: name, addr } = here();
  const sheet = book.sheets.get(norm(name));
  const point = pt(addr);
  if (!point || !sheet) return;
  if (enterTab) {
    const hidden: HiddenLines = {
      row: row => rowIsHidden(sheet, row),
      column: column => columnIsHidden(sheet, column),
    };
    const next = withinContent(nextGridAddress(point, enterTab, sheet.merges, hidden), point, sheet, hidden);
    if (next && next !== selectionAddress(addr, sheet.merges))
      go(state(name, next), { focusGrid: true, record: false });
    return;
  }
  const address = gridKeyTarget(e, point, sheet);
  // With Shift the keys extend the selected range, as in Excel.
  if (e.shiftKey) {
    if (address) extendSelection(state(name, address));
    return;
  }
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
  const hidden: HiddenLines = { row: row => rowIsHidden(sheet, row), column: column => columnIsHidden(sheet, column) };
  const target =
    step && !e.ctrlKey
      ? nextGridAddress(point, step, sheet.merges, hidden)
      : keyboardTargetAddress(
          e.key,
          e.ctrlKey,
          point,
          sheet,
          { space: gridCapacity.rowSpace, height: row => rowHeight(sheet, row) },
          hidden,
        );
  return withinContent(target, point, sheet, hidden);
}
/**
 * Stops a move at the sheet's last row and column with content, where scrolling stops too. From a cell past them,
 * reached by its address, a move goes no further out.
 */
function withinContent(target: string | null, point: CellPosition, sheet: ViewerSheet, hidden: HiddenLines) {
  const to = target && pt(target);
  if (!to) return null;
  const last = contentLimit(sheet, point);
  if (to.r <= last.r && to.c <= last.c) return target;
  const r = visibleRow(Math.min(to.r, last.r), -1, hidden),
    c = visibleColumn(Math.min(to.c, last.c), -1, hidden);
  return selectionAddress(a1(r, c), sheet.merges);
}

/**
 * Ctrl+[ goes to the selected cell's first direct source and Ctrl+] to the first formula that refers to it, as in
 * Excel: one on the same sheet first, a range marked whole. The move is kept in the history, so Back returns.
 */
function goToNeighbour(dependents: boolean) {
  const { sheet, addr } = here();
  const refs = (dependents ? dependentReferences(sheet, addr) : (tracedFormula(sheet, addr)?.refs ?? [])).filter(
    (ref): ref is SheetRange => ref.literal == null && !!ref.sheet && ref.r1 >= 1 && ref.c1 >= 1,
  );
  const target = refs.find(ref => sameSheet(ref.sheet, sheet)) ?? refs[0];
  if (!target) {
    $('status-announcement').textContent = dependents ? 'このセルを参照する数式はありません' : '参照元はありません';
    return;
  }
  const whole = target.r1 !== target.r2 || target.c1 !== target.c2;
  go(state(target.sheet, a1(target.r1, target.c1)), { focusGrid: true, range: whole ? target : null });
}
function sameSheet(a: string, b: string) {
  return norm(a) === norm(b);
}
