'use strict';
// The sheet grid's layout: keeping the selected cell in view and dragging a column's width.
const rowHeadingWidth = 41;
const defaultColumnWidth = 92;

function keepCellVisible(scroller: HTMLElement, grid: HTMLTableElement, button: HTMLButtonElement) {
  revealInSheet(scroller, grid, button);
  // Opening the check list or using a short window can push the sheet below the browser viewport.
  // Re-read the cell bounds after moving the sheet so the outer page also reveals the actual destination.
  revealInPage(button);
}
/** Scrolls the sheet so the cell is clear of the row and column headings. */
function revealInSheet(scroller: HTMLElement, grid: HTMLTableElement, button: HTMLButtonElement) {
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
}
function revealInPage(button: HTMLButtonElement) {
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
