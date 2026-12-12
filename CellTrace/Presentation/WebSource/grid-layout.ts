'use strict';
// The sheet grid's layout: keeping the selected cell in view and dragging a column's width.
const rowHeadingWidth = 41;
const defaultColumnWidth = 92;

function measureMaximumDigitWidth(fontName: string, fontSize: number): number {
  const context = document.createElement('canvas').getContext('2d');
  if (!context) throw new Error('Excel列幅の計算に必要なCanvas 2D contextを作成できません。');
  if (!fontName.trim() || !Number.isFinite(fontSize) || fontSize <= 0)
    throw new Error('ワークブックの標準フォント情報が不正です。');

  const escapedFontName = fontName.replaceAll('\\', '\\\\').replaceAll('"', '\\"');
  context.font = `${(fontSize * 96) / 72}px "${escapedFontName}"`;
  const width = Math.max(...'0123456789'.split('').map(digit => context.measureText(digit).width));
  const maximumDigitWidth = Math.round(width);
  if (!Number.isFinite(maximumDigitWidth) || maximumDigitWidth <= 0)
    throw new Error('ワークブックの標準フォント幅を測定できません。');
  return maximumDigitWidth;
}

function excelColumnWidthToPixels(width: number, maximumDigitWidth: number, includePadding = true): number {
  if (width <= 0) return 0;
  const pixels = Math.floor((Math.floor(256 * width + Math.floor(128 / maximumDigitWidth)) / 256) * maximumDigitWidth);
  return pixels + (includePadding ? 5 : 0);
}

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
  resetWidth: number,
  columnLabel: string,
) {
  const minimumWidth = 48;
  const maximumWidth = 640;
  let drag: { id: number; x: number; width: number } | null = null;
  handle.setAttribute('role', 'separator');
  handle.setAttribute('aria-orientation', 'vertical');
  handle.setAttribute('aria-label', `${columnLabel}列の幅。左右の矢印キーで変更、HomeでExcelの幅に戻します。`);
  handle.setAttribute('aria-controls', 'grid');
  handle.setAttribute('aria-keyshortcuts', 'ArrowLeft ArrowRight Home End');
  handle.setAttribute('aria-valuemin', '0');
  handle.tabIndex = 0;
  const refreshValue = () => {
    const width = currentWidth();
    handle.setAttribute('aria-valuemax', String(Math.max(maximumWidth, width)));
    handle.setAttribute('aria-valuenow', String(width));
    handle.setAttribute('aria-valuetext', width === 0 ? '非表示' : `${width} ピクセル`);
  };
  const applyAndRefresh = (width: number) => {
    applyWidth(width);
    refreshValue();
  };
  refreshValue();
  handle.addEventListener('pointerdown', e => {
    if (!e.isPrimary || e.button !== 0) return;
    e.preventDefault();
    handle.focus({ preventScroll: true });
    drag = { id: e.pointerId, x: e.clientX + scroller.scrollLeft, width: currentWidth() };
    handle.setPointerCapture(e.pointerId);
    scroller.classList.add('resizing');
  });
  handle.addEventListener('pointermove', e => {
    if (e.pointerId !== drag?.id) return;
    applyAndRefresh(
      Math.min(maximumWidth, Math.max(minimumWidth, Math.round(drag.width + e.clientX + scroller.scrollLeft - drag.x))),
    );
  });
  const end = (e: PointerEvent) => {
    if (e.pointerId !== drag?.id) return;
    drag = null;
    scroller.classList.remove('resizing');
  };
  for (const type of ['pointerup', 'pointercancel', 'lostpointercapture'] as const) handle.addEventListener(type, end);
  handle.addEventListener('dblclick', () => applyAndRefresh(resetWidth));
  handle.addEventListener('keydown', e => {
    const width = currentWidth();
    let next: number;
    switch (e.key) {
      case 'ArrowLeft':
        next = Math.max(0, width - 16);
        break;
      case 'ArrowRight':
        next = width >= maximumWidth ? width : Math.min(maximumWidth, width + 16);
        break;
      case 'Home':
        next = resetWidth;
        break;
      case 'End':
        next = maximumWidth;
        break;
      default:
        return;
    }
    e.preventDefault();
    applyAndRefresh(next);
  });
}
