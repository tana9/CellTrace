'use strict';
// The sheet's column widths: the width Excel saved for each column, and the width the user dragged it to.

/** The run of rows or columns holding the given one, found by a binary search over runs sorted by position. */
function sortedRunAt<T>(runs: readonly T[], line: number, first: (run: T) => number, last: (run: T) => number) {
  let low = 0,
    high = runs.length - 1;
  while (low <= high) {
    const middle = Math.floor((low + high) / 2);
    const run = runs[middle];
    if (line < first(run)) high = middle - 1;
    else if (line > last(run)) low = middle + 1;
    else return run;
  }
  return undefined;
}
/** The saved range holding the column. */
function columnWidthRange(sheet: ViewerSheet, column: number): ColumnWidthRange | undefined {
  return sortedRunAt(
    sheet.columnWidthRanges,
    column,
    range => range.firstColumn,
    range => range.lastColumn,
  );
}
/** The column's width in Excel, in pixels; 0 for a hidden column. */
function excelColumnWidth(sheet: ViewerSheet, column: number): number {
  const range = columnWidthRange(sheet, column);
  return range?.isHidden ? 0 : (range?.width ?? sheet.defaultColumnWidthPx);
}
/** The column's width on screen: the user's width, else Excel's. */
function columnWidth(sheet: ViewerSheet, column: number): number {
  return sheet.widths.get(column) ?? excelColumnWidth(sheet, column);
}
function columnIsHidden(sheet: ViewerSheet, column: number): boolean {
  return columnWidth(sheet, column) === 0;
}
