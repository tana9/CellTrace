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
  // As Excel's Find Next: the first match is shown at once, with the list open and the focus kept.
  if (activeCellSearch?.result.count) browseCellSearchMatch(0);
});
/** Searches from the given cell, as Excel does, and whole values only when 完全一致 is on. */
function runCellSearch(query: string, from: CellKey) {
  const exact = ($('search-exact') as HTMLInputElement).checked;
  startCellSearch(query, searchWorkbookCells(query, book.sheets.values(), from.sheet, display, { exact, from }), from);
}
// Turning 完全一致 on or off searches again, from where the search started.
$('search-exact').addEventListener('change', searchAgainWithExact);
function searchAgainWithExact() {
  const search = activeCellSearch;
  if (search && nav.current) runCellSearch(search.query, search.from ?? nav.current);
}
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
  if (e.isComposing) return;
  if (handleSearchBoxKey(e)) {
    e.preventDefault();
    e.stopPropagation();
    return;
  }
  if (e.key !== 'Escape') return;
  e.preventDefault();
  e.stopPropagation();
  settleSearchBrowse();
  closeCellSearch();
  $('address').removeAttribute('aria-invalid');
  if (nav.current) $('address').value = cellName(nav.current.sheet, nav.current.addr);
  selectedGridButton()?.focus({ preventScroll: true });
});

/**
 * The search from the keyboard, the focus staying in the box:
 * - ↓ and ↑ go through the list's matches, the sheet showing each;
 * - Enter with the query unchanged goes to the next match, Shift+Enter to the previous one, coming round at the ends;
 * - Ctrl+Enter goes to the current match on the sheet, the focus with it;
 * - Alt+W turns 完全一致 on or off.
 * Returns whether the key was the search's.
 */
function handleSearchBoxKey(e: KeyboardEvent): boolean {
  if (e.altKey && !e.ctrlKey && e.key.toLowerCase() === 'w') {
    const exact = $('search-exact') as HTMLInputElement;
    exact.checked = !exact.checked;
    searchAgainWithExact();
    return true;
  }
  const search = activeCellSearch;
  if (!search || e.altKey) return false;
  const sameQuery = $('address').value.trim() === search.query;
  const last = search.result.matches.length - 1;
  if ((e.key === 'ArrowDown' || e.key === 'ArrowUp') && !e.ctrlKey && !$('cell-search').hidden) {
    const next = e.key === 'ArrowDown' ? search.index + 1 : search.index - 1;
    if (next >= 0 && next <= last) browseCellSearchMatch(next);
    return true;
  }
  if (e.key !== 'Enter' || !sameQuery) return false;
  if (e.ctrlKey) {
    selectCellSearchMatch(Math.max(0, search.index));
    return true;
  }
  if ($('cell-search').hidden) renderCellSearch(search.query, search.result);
  stepCellSearch(e.shiftKey ? -1 : 1, browseCellSearchMatch);
  return true;
}
