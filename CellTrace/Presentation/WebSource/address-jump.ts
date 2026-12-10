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
  const result = searchWorkbookCells(query, book.sheets.values(), nav.current.sheet, display);
  startCellSearch(query, result);
});
$('close-search').addEventListener('click', dismissSheetSearch);
$('cell-match-clear').addEventListener('click', dismissSheetSearch);
$('address').addEventListener('input', () => {
  clearCellSearch();
  $('address').removeAttribute('aria-invalid');
});
$('address').addEventListener('keydown', e => {
  if (e.key === 'Escape' && !$('cell-search').hidden) {
    e.preventDefault();
    clearCellSearch();
  }
});
