'use strict';
// Text running over the empty cells on its right, as in Excel.

/**
 * Text runs into the empty cells on its right, as in Excel, filled or not: up to the next cell with content, a merged area
 * or the window's edge. Numbers, dates, TRUE/FALSE and errors stay in their cells, and a hidden column's text stays hidden.
 */
function spillWidth(view: GridView, gridCell: GridCell, mergeAt: readonly (Bounds | undefined)[]): number {
  const { r, c, item, merge } = gridCell;
  if (merge || item?.valueType !== 'Text' || !display(item) || columnIsHidden(view.sheet, c)) return 0;
  let width = 0;
  for (let j = c + 1; j < view.c0 + view.columns; j++) {
    if (mergeAt[(r - view.r0) * view.columns + (j - view.c0)] || hasContent(cell(view.sheet.name, a1(r, j)))) break;
    width += columnWidth(view.sheet, j);
  }
  return width;
}
/** Whether a cell stops text running over it: a value or a formula does, a fill or a comment alone does not. */
function hasContent(item: CellDto | undefined): boolean {
  return gridText(item) !== '';
}
/** Sets how far each text cell runs over; again after a column is resized. */
function applyGridSpill(view: GridView) {
  const mergeAt = mergesInWindow(view.sheet.merges, view);
  for (const gridCell of view.cells) {
    gridCell.spill = spillWidth(view, gridCell, mergeAt);
    if (!gridCell.spill && !gridCell.spillText) continue;
    if (!gridCell.spillText) {
      gridCell.spillText = el('span', display(gridCell.item!));
      gridCell.spillText.className = 'cell-text';
      gridCell.button.replaceChildren(gridCell.spillText);
    }
    gridCell.button.style.setProperty('--spill', gridCell.spill + 'px');
    if (gridCell.spill) gridCell.button.classList.add('spills');
    else gridCell.button.classList.remove('spills');
  }
}
