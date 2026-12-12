'use strict';
// A range of cells selected with Shift, as in Excel, and the totals of its saved values for checking sums by eye.

/**
 * Where a Shift selection started, and the cell it reached. The range holds while the selected cell is still the
 * one it reached, so any other move drops it without each move having to.
 */
const rangeSelection = { anchor: null as CellKey | null, end: null as CellKey | null };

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
function rangeTotals(sheet: ViewerSheet, range: Bounds): RangeTotals {
  const totals: RangeTotals = { count: 0, numbers: 0, sum: 0, shownSum: 0, missing: 0, errors: 0 };
  for (const [address, item] of sheet.map) {
    const point = pt(address);
    if (!point || !includes(range, point)) continue;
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

// Shift+click extends the selection to the clicked cell instead of moving to it.
$('grid').addEventListener(
  'click',
  e => {
    if (!e.shiftKey || !grid) return;
    const target = grid.cells.find(cell => cell.button === e.target || cell.button.contains(e.target as Node));
    if (!target) return;
    e.preventDefault();
    e.stopPropagation();
    extendSelection(state(grid.sheet.name, target.merge ? a1(target.merge.r1, target.merge.c1) : target.label));
  },
  true,
);
