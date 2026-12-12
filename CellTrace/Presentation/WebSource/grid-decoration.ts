'use strict';
// The grid cells' marks: selection, sources and dependents, pins, comments and formula review, and Excel's look.

// Selection, highlight and review marks: everything that changes when the user moves within the window.
function decorateGrid(
  view: GridView,
  p: CellPosition,
  addr: string,
  highlight: GridHighlight,
): HTMLButtonElement | null {
  let selection: HTMLButtonElement | null = null;
  const range = selectedRange();
  for (const gridCell of view.cells) {
    const b = gridCell.button;
    const selected = gridCell.label === addr || Boolean(gridCell.merge && includes(gridCell.merge, p));
    const inRange = !selected && range !== null && includes(range, gridCell);
    const { className, text } = cellDecoration(view.sheet, gridCell, selected, highlight, inRange);
    b.className = className;
    b.title = text;
    b.setAttribute('aria-label', text);
    b.tabIndex = selected ? 0 : -1;
    b.setAttribute('aria-selected', String(selected || inRange));
    if (selected) selection = b;
  }
  for (const [row, th] of view.rowHeads) th.className = row === p.r ? 'active-head' : '';
  for (const [column, th] of view.columnHeads) th.className = columnHeadClass(view.sheet, column, p.c);
  return selection;
}
/** A cell's classes and its tooltip, which is also its label. */
function cellDecoration(
  sheet: ViewerSheet,
  gridCell: GridCell,
  selected: boolean,
  highlight: GridHighlight,
  inRange = false,
) {
  const { r, c, label, merge, item, title, look } = gridCell;
  const highlighted = isHighlightedCell(r, c, merge, highlight.sources, nav.emphasis);
  const dependent = isHighlightedCell(r, c, merge, highlight.dependents, null);
  let className =
    'cell' +
    (item?.valueType === 'Number' ? ' number' : '') +
    (gridCell.spill ? ' spills' : '') +
    (selected ? ' selected' : '') +
    (inRange ? ' in-range' : '') +
    (highlighted ? ' ref' : '') +
    (dependent ? ' dependent' : '') +
    // Excel's colours give way to the marks that colour a cell: selection, sources and dependents.
    (look ? (!selected && !inRange && !highlighted && !dependent ? ' styled' : look.markInk ? ' inked' : '') : '') +
    cellFontClasses(look);
  let text = title;
  if (pinnedCells.has(cellId(sheet.name, label))) {
    className += ' pinned';
    text += '（ピン留め）';
  }
  if (item?.annotations?.length) {
    className += ' has-annotation';
    text += '（メモ・コメントあり）';
  }
  if (review.enabled && sheet.reviewByAddress.has(label)) {
    className += ' needs-review';
    text += '（数式の要確認候補）';
  }
  if (highlighted) {
    text += highlightShown.sources ? '（参照元または移動先の範囲）' : '（移動先の範囲）';
  }
  if (dependent) {
    text += '（影響先）';
  }
  return { className, text };
}
/** A column head's classes: the selected cell's column, and a column hidden in Excel or dragged to nothing. */
function columnHeadClass(sheet: ViewerSheet, column: number, activeColumn: number | undefined): string {
  return [column === activeColumn ? 'active-head' : '', columnIsHidden(sheet, column) ? 'column-hidden' : '']
    .filter(Boolean)
    .join(' ');
}
function isHighlightedCell(
  r: number,
  c: number,
  merge: Bounds | undefined,
  refs: readonly Bounds[],
  jumpedRange: Bounds | null,
) {
  const bounds = merge ?? { r1: r, r2: r, c1: c, c2: c };
  const intersects = (range: Bounds) =>
    range.r1 <= bounds.r2 && range.r2 >= bounds.r1 && range.c1 <= bounds.c2 && range.c2 >= bounds.c1;
  return Boolean(jumpedRange && intersects(jumpedRange)) || refs.some(intersects);
}
