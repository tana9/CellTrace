'use strict';
// The address box: jump to a cell such as Sheet!B3, or search the workbook's values and formulas.

/** Jumps when the query is an address; returns false when it is not one and should be searched instead. */
function jumpToAddress(query: string, from: CellKey): boolean {
  const [sh, rest] = split(query.replace('！', '!'));
  const sheet = sh ? sheetKey(sh) : from.sheet;
  const addr = pt(rest.trim().normalize('NFKC'));
  if (sheet && addr) {
    clearCellSearch();
    go(state(sheet, addr.addr), { setOrigin: true, focusGrid: true });
    return true;
  }
  if (sh && addr) {
    clearCellSearch();
    $('address').setAttribute('aria-invalid', 'true');
    reportStatus('シートが見つかりません：' + sh);
    return true;
  }
  return false;
}
function dismissSheetSearch() {
  clearCellSearch();
  $('address').focus();
}
$('jump').addEventListener('submit', e => {
  e.preventDefault();
  const query = $('address').value.trim();
  if (!query || !nav.current) return;
  $('address').removeAttribute('aria-invalid');
  if (jumpToAddress(query, nav.current)) return;
  runCellSearch(query, nav.current);
});
/** Searches from the given cell, as Excel does, and whole values only when 完全一致 is on. */
function runCellSearch(query: string, from: CellKey) {
  const exact = ($('search-exact') as HTMLInputElement).checked;
  startCellSearch(query, searchWorkbookCells(query, book.sheets.values(), from.sheet, display, { exact, from }), from);
}
// Turning 完全一致 on or off searches again, from where the search started.
$('search-exact').addEventListener('change', () => {
  const search = activeCellSearch;
  if (search && nav.current) runCellSearch(search.query, search.from ?? nav.current);
});
$('close-search').addEventListener('click', dismissSheetSearch);
$('cell-match-clear').addEventListener('click', dismissSheetSearch);
$('address').addEventListener('input', () => {
  clearCellSearch();
  $('address').removeAttribute('aria-invalid');
});
/**
 * Escape goes back to the sheet's selected cell, as Excel's Find box and Name Box do: the list closes, the box shows the
 * cell's address again, and the search stays for F3 and Shift+F4. Escape while converting Japanese input is the IME's.
 */
$('address').addEventListener('keydown', e => {
  if (e.key !== 'Escape' || e.isComposing) return;
  e.preventDefault();
  e.stopPropagation();
  closeCellSearch();
  $('address').removeAttribute('aria-invalid');
  if (nav.current) $('address').value = cellName(nav.current.sheet, nav.current.addr);
  selectedGridButton()?.focus({ preventScroll: true });
});
