'use strict';
// A range of cells selected with Shift, as in Excel, and the totals of its saved values for checking sums by eye.

/**
 * Where a Shift selection started, and the cell it reached. The range holds while the selected cell is still the
 * one it reached, so any other move drops it without each move having to.
 */
const rangeSelection = { anchor: null as CellKey | null, end: null as CellKey | null };
/**
 * A press on a cell that may become a drag: dragging across cells selects the range from where it started, as in
 * Excel; a press that ends where it started is an ordinary click.
 */
const cellDrag = { start: null as CellKey | null, moved: false };

/** The selected range on the selected cell's sheet; null when no more than one cell is selected. */
function selectedRange(): Bounds | null {
  const { anchor, end } = rangeSelection;
  const current = nav.current;
  if (!anchor || !end || !current || current.sheet !== end.sheet || current.addr !== end.addr) return null;
  if (anchor.sheet !== end.sheet || anchor.addr === end.addr) return null;
  const from = pt(anchor.addr),
    to = pt(end.addr);
  if (!from || !to) return null;
  return {
    r1: Math.min(from.r, to.r),
    c1: Math.min(from.c, to.c),
    r2: Math.max(from.r, to.r),
    c2: Math.max(from.c, to.c),
  };
}
/** Extends the selection from where it started, or from the selected cell, to the target cell. */
function extendSelection(target: CellKey) {
  const current = here();
  if (!selectedRange()) rangeSelection.anchor = current;
  rangeSelection.end = target;
  if (target.addr === current.addr && target.sheet === current.sheet) render({ focusGrid: true });
  else go(target, { focusGrid: true, record: false });
}
function clearRangeSelection() {
  if (!selectedRange()) return false;
  rangeSelection.anchor = rangeSelection.end = null;
  render({ focusGrid: true });
  return true;
}

/** What the status bar of Excel shows for a range, from the saved values, and what is left out of it. */
interface RangeTotals {
  /** Cells with a value or a formula. */
  count: number;
  numbers: number;
  sum: number;
  /** The sum of the numbers as they are shown, rounded by their formats; null when a shown number cannot be read. */
  shownSum: number | null;
  /** Formulas whose result was not saved, which the sum leaves out. */
  missing: number;
  errors: number;
}
function rangeTotals(sheet: SheetCells, range: Bounds): RangeTotals {
  const totals: RangeTotals = { count: 0, numbers: 0, sum: 0, shownSum: 0, missing: 0, errors: 0 };
  for (const item of rangeValueCells(sheet, range)) {
    if (item.valueState === 'missingCache') {
      totals.count++;
      totals.missing++;
      continue;
    }
    if (item.valueState === 'blank' && item.formula == null) continue;
    totals.count++;
    if (item.valueType === 'Error') totals.errors++;
    if (item.valueType !== 'Number' || item.value == null) continue;
    const value = Number(item.value);
    if (!Number.isFinite(value)) continue;
    totals.numbers++;
    totals.sum += value;
    const shown = shownNumber(item.formattedValue ?? item.value);
    totals.shownSum = totals.shownSum === null || shown === null ? null : totals.shownSum + shown;
  }
  return totals;
}
/**
 * A number as its format shows it, such as 1,234 or ¥1,234 or (1,234) or △1,234 or 12.5%; null for a shown value
 * that is not a plain number, such as a date.
 */
function shownNumber(text: string): number | null {
  let s = text.normalize('NFKC').trim().replace(/[,\s]/g, '');
  let sign = 1;
  if (/^\(.*\)$/.test(s)) {
    sign = -1;
    s = s.slice(1, -1);
  }
  if (/^[△▲]/.test(s)) {
    sign = -1;
    s = s.slice(1);
  }
  s = s.replace(/^[¥$€£]|円$/g, '');
  const percent = s.endsWith('%');
  if (percent) s = s.slice(0, -1);
  if (!/^[-+]?(\d+\.?\d*|\.\d+)(E[-+]?\d+)?$/i.test(s)) return null;
  return (sign * Number(s)) / (percent ? 100 : 1);
}
const totalFormat = new Intl.NumberFormat('ja-JP', { maximumFractionDigits: 10 });
/** The range and its totals, in the status line under the sheet; hidden while a single cell is selected. */
function renderRangeSummary(sheet: ViewerSheet | undefined) {
  const summary = $('range-summary');
  const range = sheet && selectedRange();
  summary.hidden = !range;
  if (!range || !sheet) {
    summary.replaceChildren();
    return;
  }
  const totals = rangeTotals(sheet, range);
  const parts = [
    `選択 ${a1(range.r1, range.c1)}:${a1(range.r2, range.c2)}`,
    `データの個数 ${totals.count}`,
    `数値の個数 ${totals.numbers}`,
  ];
  if (totals.numbers) {
    parts.push(`合計 ${totalFormat.format(totals.sum)}`, `平均 ${totalFormat.format(totals.sum / totals.numbers)}`);
    // Formats round what they show: a column can look like it adds up to a different total than it does.
    if (totals.shownSum !== null && Math.abs(totals.shownSum - totals.sum) > 1e-9 * Math.max(1, Math.abs(totals.sum)))
      parts.push(
        `表示どおりに足すと ${totalFormat.format(totals.shownSum)}（差 ${totalFormat.format(totals.shownSum - totals.sum)}）`,
      );
  }
  if (totals.missing) parts.push(`保存結果を取得できない数式 ${totals.missing}件は合計に含みません`);
  if (totals.errors) parts.push(`エラー ${totals.errors}件`);
  summary.textContent = parts.join(' ・ ');
}

// Shift+click extends the selection to the clicked cell instead of moving to it. After a drag, the release is not a
// click on the cell under it, which would drop the range.
$('grid').addEventListener(
  'click',
  e => {
    if (cellDrag.moved) {
      cellDrag.moved = false;
      e.preventDefault();
      e.stopPropagation();
      return;
    }
    if (!e.shiftKey || !grid) return;
    const target = grid.cells.find(cell => cell.button === e.target || cell.button.contains(e.target as Node));
    if (!target) return;
    e.preventDefault();
    e.stopPropagation();
    extendSelection(state(grid.sheet.name, target.merge ? a1(target.merge.r1, target.merge.c1) : target.label));
  },
  true,
);

/** The grid cell an event happened on, as the cell it selects: a merged area's first cell. */
function cellUnderPointer(target: EventTarget | null): CellKey | null {
  if (!grid || !target) return null;
  const hit = grid.cells.find(cell => cell.button === target || cell.button.contains(target as Node));
  return hit ? state(grid.sheet.name, hit.merge ? a1(hit.merge.r1, hit.merge.c1) : hit.label) : null;
}
$('grid').addEventListener('pointerdown', e => {
  const primary = e.button === 0 && e.isPrimary !== false && !e.shiftKey && !e.ctrlKey;
  cellDrag.start = primary ? cellUnderPointer(e.target) : null;
  cellDrag.moved = false;
});
$('grid').addEventListener('pointermove', e => {
  const start = cellDrag.start;
  if (!start) return;
  if ((e.buttons & 1) === 0) return endCellDrag();
  const over = cellUnderPointer(e.target);
  if (over) dragTo(over);
});
for (const type of ['pointerup', 'pointercancel'] as const) $('grid').addEventListener(type, endCellDrag);

/** Extends a drag's selection to a cell, selecting the cell pressed first, as a click would. */
function dragTo(over: CellKey) {
  const start = cellDrag.start;
  const reached = dragReached();
  if (!start || !reached) return;
  if (over.sheet === reached.sheet && over.addr === reached.addr) return;
  if (!cellDrag.moved) {
    cellDrag.moved = true;
    if (start.sheet !== here().sheet || start.addr !== here().addr) go(start, { focusGrid: true, record: false });
  }
  extendSelection(over);
}
/** The cell a drag has reached: where it was pressed until it moves. An earlier selection's end does not count. */
function dragReached(): CellKey | null {
  return cellDrag.moved && rangeSelection.end ? rangeSelection.end : cellDrag.start;
}
function endCellDrag() {
  cellDrag.start = null;
  stopDragScroll();
}

/**
 * While a drag is held past the edge of the sheet (or over its headings), the selection grows that way a step at a
 * time, scrolling the sheet as Excel does; the further past the edge, the bigger each step.
 */
const dragScroll = { timer: 0, dr: 0, dc: 0 };
function dragEdgeStep(x: number, y: number): { dr: number; dc: number } {
  const area = $('sheet-scroll').getBoundingClientRect();
  const corner = ($('grid') as HTMLTableElement).tHead?.rows?.[0]?.cells?.[0]?.getBoundingClientRect();
  const top = corner?.bottom ?? area.top,
    left = corner?.right ?? area.left;
  const steps = (gap: number) => (gap > 0 ? 1 + Math.floor(gap / 40) : 0);
  return { dr: steps(y - area.bottom) - steps(top - y), dc: steps(x - area.right) - steps(left - x) };
}
function stepDrag() {
  const start = cellDrag.start;
  const reached = dragReached();
  const at = reached && pt(reached.addr);
  if (!start || !reached || !at) return stopDragScroll();
  const sheet = book.sheets.get(norm(reached.sheet));
  if (!sheet) return stopDragScroll();
  const last = contentLimit(sheet, at);
  const r = Math.min(last.r, Math.max(1, at.r + dragScroll.dr)),
    c = Math.min(last.c, Math.max(1, at.c + dragScroll.dc));
  dragTo(state(reached.sheet, a1(r, c)));
}
function stopDragScroll() {
  if (dragScroll.timer) clearInterval(dragScroll.timer);
  dragScroll.timer = 0;
}
document.addEventListener('pointermove', e => {
  if (!cellDrag.start) return;
  if ((e.buttons & 1) === 0) return endCellDrag();
  const { dr, dc } = dragEdgeStep(e.clientX, e.clientY);
  dragScroll.dr = dr;
  dragScroll.dc = dc;
  if (!dr && !dc) stopDragScroll();
  else if (!dragScroll.timer) {
    stepDrag();
    dragScroll.timer = setInterval(stepDrag, 60);
  }
});
// A release outside the sheet ends the drag too.
document.addEventListener('pointerup', endCellDrag);
