'use strict';
// Drawing the inspected cell: the detail panel, the grid and the references, after every move.

interface RenderOptions {
  /** Put the keyboard focus on the selected cell. */
  focusGrid?: boolean;
  /** Scroll the sheet and the page back to where this history entry left them. */
  viewport?: NavigationSnapshot | null;
  /** Mark the selected cell as the end of a jump, so it briefly stands out. */
  announceJump?: boolean;
  /** Scroll the selected cell into view without moving the focus. */
  revealGrid?: boolean;
}
function render({ focusGrid = false, viewport = null, announceJump = false, revealGrid = false }: RenderOptions = {}) {
  renderHistoryControls();
  const target = inspectedCell();
  $('inspector-body').hidden = !target;
  $('formula-list-no-detail').hidden = !!target;
  $('formula-list-open-cell').hidden = !formulaListIsOpen() || !target;
  $('jump-to-grid').hidden = formulaListIsOpen() || !target;
  if (!target) {
    sourcePreview.clear();
    return;
  }
  const { sheet, addr } = target;
  if (!formulaListIsOpen()) nav.lastAddress.set(sheet, addr);
  const point = pt(addr),
    sheetData = book.sheets.get(norm(sheet));
  if (!point || !sheetData) return;
  const relationship = tracedFormula(sheet, addr) ?? { refs: [], warnings: [] };
  renderSelection(sheet, addr, cell(sheet, addr), relationship.refs);
  renderReviewDetail(sheet, review.enabled ? sheetData.reviewByAddress.get(addr) : undefined, openReviewCell);
  let selection = formulaListIsOpen() ? null : drawCurrentGrid(sheetData, point);
  renderRangeSummary(formulaListIsOpen() ? undefined : sheetData);
  if ((focusGrid || revealGrid) && selection) {
    if (focusGrid) selection.focus({ preventScroll: true });
    if (!viewport) keepCellVisible($('sheet-scroll'), $('grid'), selection);
  }
  renderReferences(sheet, point, relationship);
  if (viewport) restoreViewport(viewport);
  // The scroll position is settled now: draw whatever of it the window around the cell leaves out.
  selection = coverVisibleCells() ?? selection;
  if (announceJump && selection) selection.className += ' jump-target';
  followSheetInFormulaList(target);
}
function restoreViewport(viewport: NavigationSnapshot) {
  setScroll($('sheet-scroll'), viewport.grid);
  setScroll(document.scrollingElement, viewport.page);
}
