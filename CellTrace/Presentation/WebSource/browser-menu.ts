'use strict';
// The browser's own right-click menu (back, refresh, inspect), kept away from the app.

/**
 * In the app the browser's own menu offers back, refresh and inspect, none of which belong here. It stays for
 * typing (cut, copy, paste) and for selected text (copy). An exported report opened in a browser keeps it.
 */
function keepsBrowserMenu(e: MouseEvent): boolean {
  if (book.reportMode) return true;
  const target = e.target instanceof HTMLElement ? e.target : null;
  if (target?.closest?.('input, textarea, select, [contenteditable="true"]')) return true;
  const selection = globalThis.getSelection?.();
  return !!selection && !selection.isCollapsed && selection.toString().trim() !== '';
}
document.addEventListener('contextmenu', e => {
  if (!e.defaultPrevented && !keepsBrowserMenu(e)) e.preventDefault();
});
