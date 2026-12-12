'use strict';
// The sheet's column widths: the width Excel saved for each column, and the width the user dragged it to.

/** The saved range holding the column, found by a binary search over the sorted ranges. */
function columnWidthRange(sheet: ViewerSheet, column: number): ColumnWidthRange | undefined {
  let low = 0,
    high = sheet.columnWidthRanges.length - 1;
  while (low <= high) {
    const middle = Math.floor((low + high) / 2);
    const range = sheet.columnWidthRanges[middle];
    if (column < range.firstColumn) high = middle - 1;
    else if (column > range.lastColumn) low = middle + 1;
    else return range;
  }
  return undefined;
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
