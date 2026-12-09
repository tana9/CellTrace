'use strict';
const rowHeadingWidth = 41;
const defaultColumnWidth = 92;
type GridStep = readonly [number, number];
const arrowSteps = new Map<string, GridStep>([
  ['ArrowUp', [-1, 0]],
  ['ArrowDown', [1, 0]],
  ['ArrowLeft', [0, -1]],
  ['ArrowRight', [0, 1]],
]);

function nextGridAddress(point: CellPosition, step: GridStep, merges: readonly Bounds[]): string | null {
  const [dr, dc] = step;
  const from = merges.find(range => includes(range, point));
  const r = (dr < 0 ? (from?.r1 ?? point.r) : dr > 0 ? (from?.r2 ?? point.r) : point.r) + dr;
  const c = (dc < 0 ? (from?.c1 ?? point.c) : dc > 0 ? (from?.c2 ?? point.c) : point.c) + dc;
  if (r < 1 || r > 1048576 || c < 1 || c > 16384) return null;
  const to = merges.find(range => includes(range, { r, c }));
  return to ? ab(to.c1) + to.r1 : ab(c) + r;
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
function dataEdgeAddress(point: CellPosition, step: GridStep, sheet: KeyboardSheet): string | null {
  const next = (from: string) => {
    const p = pt(from);
    return p ? nextGridAddress(p, step, sheet.merges) : null;
  };
  const start = selectionAddress(point.addr, sheet.merges);
  let candidate = next(start);
  if (!candidate) return null;
  if (isFilledCell(sheet, start) && isFilledCell(sheet, candidate)) {
    for (let after = next(candidate); after && isFilledCell(sheet, after); after = next(candidate)) candidate = after;
    return candidate;
  }
  const used = usedBounds(sheet);
  const [dr, dc] = step;
  const pastUsed = (address: string) => {
    const p = pt(address);
    return !p || !used || (dr > 0 && p.r > used.r2) || (dc > 0 && p.c > used.c2);
  };
  while (!pastUsed(candidate)) {
    if (isFilledCell(sheet, candidate)) return candidate;
    const after = next(candidate);
    if (!after) return candidate;
    candidate = after;
  }
  // Nothing filled ahead: the used range's edge if it is still ahead, else the sheet's edge.
  const usedEdge = used && (dr > 0 ? used.r2 > point.r : used.c2 > point.c);
  const row = dr > 0 ? (usedEdge ? used.r2 : 1048576) : point.r;
  const column = dc > 0 ? (usedEdge ? used.c2 : 16384) : point.c;
  return selectionAddress(ab(column) + row, sheet.merges);
}

/** The cell that Home, Ctrl+Home, Ctrl+End, PgUp, PgDn or Ctrl+arrow moves to, or null for other keys. */
function keyboardTargetAddress(
  key: string,
  ctrl: boolean,
  point: CellPosition,
  sheet: KeyboardSheet,
  pageRows: number,
): string | null {
  const at = (r: number, c: number) =>
    selectionAddress(ab(Math.min(16384, Math.max(1, c))) + Math.min(1048576, Math.max(1, r)), sheet.merges);
  if (key === 'Home') return ctrl ? at(1, 1) : at(point.r, 1);
  if (key === 'End' && ctrl) {
    const used = usedBounds(sheet);
    return used ? at(used.r2, used.c2) : at(1, 1);
  }
  if ((key === 'PageUp' || key === 'PageDown') && !ctrl)
    return at(point.r + (key === 'PageUp' ? -pageRows : pageRows), point.c);
  const step = arrowSteps.get(key);
  return step && ctrl ? dataEdgeAddress(point, step, sheet) : null;
}

function keepCellVisible(scroller: HTMLElement, grid: HTMLTableElement, button: HTMLButtonElement) {
  const area = scroller.getBoundingClientRect();
  const target = button.getBoundingClientRect();
  const left = area.left + rowHeadingWidth;
  const top = area.top + (grid.tHead?.offsetHeight ?? 0);
  const right = area.left + scroller.clientWidth;
  const bottom = area.top + scroller.clientHeight;
  if (target.left < left || target.width > right - left) scroller.scrollLeft += target.left - left;
  else if (target.right > right) scroller.scrollLeft += target.right - right;
  if (!book.reportMode) {
    if (target.top < top || target.height > bottom - top) scroller.scrollTop += target.top - top;
    else if (target.bottom > bottom) scroller.scrollTop += target.bottom - bottom;
  }

  // Opening the check list or using a short window can push the sheet below the browser viewport.
  // Re-read the cell bounds after moving the sheet so the outer page also reveals the actual destination.
  const page = document.scrollingElement;
  if (!page) return;
  const cell = button.getBoundingClientRect();
  const height = document.documentElement.clientHeight;
  const margin = 12;
  if (cell.top < 0 || cell.height > height) page.scrollTop += Math.floor(cell.top - margin);
  else if (cell.bottom > height) page.scrollTop += Math.ceil(cell.bottom - height + margin);
}

function attachColumnResizer(
  handle: HTMLElement,
  currentWidth: () => number,
  applyWidth: (value: number) => void,
  scroller: HTMLElement,
) {
  let drag: { id: number; x: number; width: number } | null = null;
  handle.addEventListener('pointerdown', e => {
    if (!e.isPrimary || e.button !== 0) return;
    e.preventDefault();
    drag = { id: e.pointerId, x: e.clientX + scroller.scrollLeft, width: currentWidth() };
    handle.setPointerCapture(e.pointerId);
    scroller.classList.add('resizing');
  });
  handle.addEventListener('pointermove', e => {
    if (e.pointerId !== drag?.id) return;
    applyWidth(Math.min(640, Math.max(48, Math.round(drag.width + e.clientX + scroller.scrollLeft - drag.x))));
  });
  const end = (e: PointerEvent) => {
    if (e.pointerId !== drag?.id) return;
    drag = null;
    scroller.classList.remove('resizing');
  };
  for (const type of ['pointerup', 'pointercancel', 'lostpointercapture'] as const) handle.addEventListener(type, end);
  handle.addEventListener('dblclick', () => applyWidth(defaultColumnWidth));
}
