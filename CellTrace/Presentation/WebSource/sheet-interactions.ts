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

function keepCellVisible(scroller: HTMLElement, grid: HTMLTableElement, button: HTMLButtonElement) {
  const area = scroller.getBoundingClientRect();
  const target = button.getBoundingClientRect();
  const left = area.left + rowHeadingWidth;
  const top = area.top + (grid.tHead?.offsetHeight ?? 0);
  const right = area.left + scroller.clientWidth;
  const bottom = area.top + scroller.clientHeight;
  if (target.left < left || target.width > right - left) scroller.scrollLeft += target.left - left;
  else if (target.right > right) scroller.scrollLeft += target.right - right;
  if (target.top < top || target.height > bottom - top) scroller.scrollTop += target.top - top;
  else if (target.bottom > bottom) scroller.scrollTop += target.bottom - bottom;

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
