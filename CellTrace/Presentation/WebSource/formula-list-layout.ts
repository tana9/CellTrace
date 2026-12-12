'use strict';
// Where the formula list shows: below the sheet, in place of the sheet or not at all, and the buttons that switch it.

let sheetDetail: Pick<typeof nav, 'mode' | 'traceView' | 'impactPage' | 'impactCache'> | null = null;
/**
 * Where the list shows: not at all, below the sheet (choosing a line moves the sheet to its cell), or in place
 * of the sheet (choosing a line only shows its detail, and the sheet stays where it was).
 */
type FormulaListLayout = 'hidden' | 'docked' | 'full';
function setFormulaListLayout(layout: FormulaListLayout) {
  formulaList.open = layout === 'full';
  formulaList.docked = layout === 'docked';
  $('sheet-view').hidden = layout === 'full';
  $('formula-list-panel').hidden = layout === 'hidden';
  $('formula-dock-splitter').hidden = layout !== 'docked';
  if (layout === 'docked') {
    $('workspace').classList.add('formula-docked');
    refreshFormulaDock();
  } else $('workspace').classList.remove('formula-docked');
  // The open list closes from its own × button, so the button by the sheet tabs only opens it.
  $('workbook-view-formulas').hidden = layout !== 'hidden';
  const expand = $('formula-list-expand');
  expand.hidden = book.reportMode;
  expand.setAttribute('aria-pressed', String(layout === 'full'));
  expand.textContent = layout === 'full' ? '表と並べる' : '一覧を広げる';
  expand.title = layout === 'full' ? '表の下に一覧を表示' : '表を隠して一覧を広げる';
}
/** Leaves the list shown in place of the sheet: the sheet comes back and its detail panel with it. */
function hideFormulaList(): void {
  if (!formulaList.open) return;
  formulaList.scroll = readScroll($('formula-list-scroll'));
  setFormulaListLayout('hidden');
  restoreSheetDetail();
}
/** Closes the list in either layout. */
function closeFormulaList(): void {
  if (formulaList.open) hideFormulaList();
  else if (formulaList.docked) {
    formulaList.scroll = readScroll($('formula-list-scroll'));
    setFormulaListLayout('hidden');
  }
}
/** Keeps the sheet view's reference panel to restore when the list closes; the list starts on sources. */
function saveSheetDetail() {
  saveTraceScroll();
  sheetDetail = { mode: nav.mode, traceView: nav.traceView, impactPage: nav.impactPage, impactCache: nav.impactCache };
  nav.mode = 'src';
  resetFormulaDetailNavigation();
}
function restoreSheetDetail() {
  if (sheetDetail) Object.assign(nav, sheetDetail);
  sheetDetail = null;
}
function showFormulaList(): void {
  if (!nav.current || formulaList.open || formulaList.docked) return;
  clearCellSearch();
  const full = formulaList.preferFull || book.reportMode;
  if (full) saveSheetDetail();
  setFormulaListLayout(full ? 'full' : 'docked');
  if (!formulaList.inventory) {
    // Built on first open: a workbook that never shows the list never pays for it.
    refreshFormulaSheets((formulaList.inventory = buildFormulaInventory(book.sheets.values())), here().sheet);
    refreshFormulaColumns();
    filterFormulaList(here());
  } else if (!followFormulaScope(here())) {
    renderFormulaListPage();
  }
  if (formulaList.revealOnReturn) {
    revealFormulaListRow();
    formulaList.revealOnReturn = false;
  }
  updateFormulaListReviewStatus();
  render();
}
// The button hides while the list is open, so the focus moves into the list: to its line, or to the filters
// when no line matches.
$('workbook-view-formulas').addEventListener('click', () => {
  showFormulaList();
  if (!formulaList.open && !formulaList.docked) return;
  const line = formulaList.buttons[formulaList.active % formulaListPageSize];
  (line ?? formulaSheetSelect).focus({ preventScroll: true });
});
$('formula-list-open-cell').addEventListener('click', () => {
  const target = inspectedCell();
  if (formulaList.open && target) go(target, { focusGrid: true });
});
/** Switches between the list below the sheet and the list in place of the sheet, and remembers the choice. */
function setFormulaListFull(full: boolean) {
  if (full === formulaList.open || (!formulaList.open && !formulaList.docked)) return;
  formulaList.preferFull = full;
  formulaListFullSetting.save(String(full));
  formulaList.scroll = readScroll($('formula-list-scroll'));
  if (full) {
    // The list's own selection starts at the sheet's cell, as when the list is opened.
    saveSheetDetail();
    setFormulaListLayout('full');
    renderFormulaListPage();
    render();
    return;
  }
  restoreSheetDetail();
  setFormulaListLayout('docked');
  renderFormulaListPage();
  // The sheet moves to the line chosen in the full list.
  const target = formulaList.rows[formulaList.selected];
  if (target) go(state(target.sheet, target.addr), { record: false, reveal: true });
  else render();
}
$('formula-list-expand').addEventListener('click', () => setFormulaListFull(!formulaList.open));
/** Closes the list from inside it; the focus goes to the button that opens it again. */
function closeFormulaListFromPanel() {
  if (!formulaList.open && !formulaList.docked) return;
  closeFormulaList();
  render();
  $('workbook-view-formulas').focus();
}
$('formula-list-close').addEventListener('click', closeFormulaListFromPanel);
// Escape on a line closes the list, as it closes the other panels.
$('formula-list-rows').addEventListener('keydown', e => {
  if (e.key !== 'Escape') return;
  e.preventDefault();
  closeFormulaListFromPanel();
});
