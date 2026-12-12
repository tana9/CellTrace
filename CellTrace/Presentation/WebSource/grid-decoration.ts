'use strict';
// The grid cells' marks: selection, sources and dependents, pins, comments and formula review.

// Selection, highlight and review marks: everything that changes when the user moves within the window.
function decorateGrid(
  view: GridView,
  p: CellPosition,
  addr: string,
  highlight: GridHighlight,
): HTMLButtonElement | null {
  let selection: HTMLButtonElement | null = null;
  for (const gridCell of view.cells) {
    const b = gridCell.button;
    const selected = gridCell.label === addr || Boolean(gridCell.merge && includes(gridCell.merge, p));
    const { className, text, labelled } = cellDecoration(view.sheet, gridCell, selected, highlight);
    b.className = className;
    b.title = text;
    if (labelled) b.setAttribute('aria-label', text);
    else b.removeAttribute('aria-label');
    b.tabIndex = selected ? 0 : -1;
    b.setAttribute('aria-current', String(selected));
    if (selected) selection = b;
  }
  for (const [row, th] of view.rowHeads) th.className = row === p.r ? 'active-head' : '';
  for (const [column, th] of view.columnHeads) th.className = column === p.c ? 'active-head' : '';
  return selection;
}
/** A cell's classes and tooltip; the tooltip becomes its label when it says more than the address and value. */
function cellDecoration(sheet: ViewerSheet, gridCell: GridCell, selected: boolean, highlight: GridHighlight) {
  const { r, c, label, merge, item, title } = gridCell;
  const highlighted = isHighlightedCell(r, c, merge, highlight.sources, nav.emphasis);
  const dependent = isHighlightedCell(r, c, merge, highlight.dependents, null);
  let className =
    'cell' +
    (item?.valueType === 'Number' ? ' number' : '') +
    (gridCell.spill ? ' spills' : '') +
    (selected ? ' selected' : '') +
    (highlighted ? ' ref' : '') +
    (dependent ? ' dependent' : '');
  let text = title;
  let labelled = false;
  if (pinnedCells.has(cellId(sheet.name, label))) {
    className += ' pinned';
    text += '（ピン留め）';
    labelled = true;
  }
  if (item?.annotations?.length) {
    className += ' has-annotation';
    text += '（メモ・コメントあり）';
    labelled = true;
  }
  if (review.enabled && sheet.reviewByAddress.has(label)) {
    className += ' needs-review';
    text += '（数式の要確認候補）';
    labelled = true;
  }
  if (highlighted) {
    text += highlightShown.sources ? '（参照元または移動先の範囲）' : '（移動先の範囲）';
    labelled = true;
  }
  if (dependent) {
    text += '（影響先）';
    labelled = true;
  }
  return { className, text, labelled };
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
