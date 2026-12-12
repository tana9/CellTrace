'use strict';
// The sheet's row heights. A row of the sheet's default height is as tall as the grid's usual row, and other
// heights keep their proportion to it: the grid's rows are taller than Excel's to stay easy to click.

/** The grid's row height in pixels, for a row of the sheet's default height. */
const gridRowHeight = 28;
/** A row Excel shows, however low, stays this tall so its cells can still be clicked. */
const minimumRowHeight = 6;

/** The sheet's rows with a height of their own, in pixels for the grid. */
function rowHeightRanges(sheet: Pick<SheetDto, 'rowHeights' | 'defaultRowHeight'>): RowHeightRange[] {
  const defaultHeight = sheet.defaultRowHeight > 0 ? sheet.defaultRowHeight : 15;
  return (sheet.rowHeights ?? []).map(range => ({
    firstRow: range.firstRow,
    lastRow: range.lastRow,
    height: range.isHidden ? 0 : Math.max(minimumRowHeight, Math.round((gridRowHeight * range.height) / defaultHeight)),
  }));
}
/** The row's height on the grid in pixels; 0 for a hidden row. */
function rowHeight(sheet: ViewerSheet, row: number): number {
  return (
    sortedRunAt(
      sheet.rowHeightRanges,
      row,
      range => range.firstRow,
      range => range.lastRow,
    )?.height ?? gridRowHeight
  );
}
function rowIsHidden(sheet: ViewerSheet, row: number): boolean {
  return rowHeight(sheet, row) === 0;
}
/** Gives a grid row its height: a hidden row collapses, one of another height sets the height of its cells. */
function applyRowHeight(row: HTMLElement, height: number) {
  if (height === 0) row.className = 'row-hidden';
  else if (height !== gridRowHeight) row.style.setProperty('--row-height', height + 'px');
}
