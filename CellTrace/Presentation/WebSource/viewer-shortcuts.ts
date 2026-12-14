'use strict';
// Page-wide shortcuts: F3 (or Excel's Shift+F4) through a search, Ctrl+G and Ctrl+F to the search box, Ctrl+PgUp/PgDn between sheets.

/** Ctrl+G (Excel's Go To) and Ctrl+F (Find) both lead to the address and search box. */
function focusSearchField(goTo: boolean) {
  if (formulaListIsOpen() && goTo) {
    hideFormulaList();
    render();
  }
  const field = (formulaListIsOpen() ? $('formula-list-search') : $('address')) as HTMLInputElement;
  // Ctrl+F comes back to the last search, as Excel's Find box keeps its text; Ctrl+G to the address.
  if (!goTo && !formulaListIsOpen()) reopenCellSearch();
  else if (goTo && nav.current) {
    closeCellSearch();
    field.value = cellName(nav.current.sheet, nav.current.addr);
  }
  field.focus();
  field.select();
}
/** Page-wide shortcuts; returns whether the key was handled. */
function handleViewerShortcut(e: KeyboardEvent): boolean {
  if (e.key === 'F1' && !e.ctrlKey && !e.shiftKey && !e.altKey && !e.metaKey && !book.reportMode) {
    const bridge =
      typeof window === 'undefined'
        ? undefined
        : (window as unknown as { chrome?: { webview?: ViewerBridge } }).chrome?.webview;
    if (bridge) {
      bridge.postMessage(ViewerCommand.Help);
      return true;
    }
  }
  if (e.key === 'Escape' && !$('history-panel').hidden) {
    closeNavigationHistory(true);
    return true;
  }
  if (!nav.current || e.altKey || e.metaKey) return false;
  if (e.key === 'F3' && !e.ctrlKey && searchNavigation.active) {
    searchNavigation.move(e.shiftKey ? -1 : 1);
    return true;
  }
  // Excel's keys for the next and the previous match after a search: Shift+F4 and Ctrl+Shift+F4.
  if (e.key === 'F4' && e.shiftKey && searchNavigation.active) {
    searchNavigation.move(e.ctrlKey ? -1 : 1);
    return true;
  }
  if (!e.ctrlKey || e.shiftKey) return false;
  const key = e.key.toLowerCase();
  if (key === 'g' || key === 'f') {
    focusSearchField(key === 'g');
    return true;
  }
  if (e.key !== 'PageUp' && e.key !== 'PageDown') return false;
  switchSheet(e.key === 'PageUp' ? -1 : 1);
  return true;
}
document.addEventListener(
  'keydown',
  e => {
    if (!e.isComposing && handleViewerShortcut(e)) e.preventDefault();
  },
  true,
);
