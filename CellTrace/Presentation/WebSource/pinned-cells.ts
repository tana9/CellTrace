'use strict';
// Pinned cells: the pin button for the inspected cell and the list of pinned cells to jump back to, each with how it
// connects to the inspected cell.

function clearPinnedCells() {
  pinnedCells.clear();
  renderPinnedCells();
}
function togglePinnedCell(target: CellKey) {
  const key = cellId(target.sheet, target.addr);
  if (!pinnedCells.delete(key)) pinnedCells.set(key, target);
  renderPinnedCells();
  renderPinButton();
  markPinnedCells();
}
function unpinCell(key: CellId) {
  pinnedCells.delete(key);
  renderPinnedCells();
  renderPinButton();
  markPinnedCells();
  $('pin-current').focus({ preventScroll: true });
}
/** The sheet marks its pinned cells: they are redrawn as a pin comes or goes. */
function markPinnedCells() {
  if (nav.current && !formulaList.open) render();
}
function renderPinButton() {
  const pinButton = $('pin-current');
  const current = inspectedCell();
  if (!current) return;
  const pinned = pinnedCells.has(cellId(current.sheet, current.addr));
  // An icon button: a filled pin when pinned. The label and tooltip carry the words.
  pinButton.setAttribute('aria-label', pinned ? 'ピン留めを解除' : 'ピン留め');
  pinButton.title = pinned ? 'このセルのピン留めを解除' : 'このセルをピン留め';
  pinButton.setAttribute('aria-pressed', String(pinned));
}
function renderPinnedCells() {
  $('pinned-panel').hidden = pinnedCells.size === 0;
  $('pinned-count').textContent = `ピン留めしたセル（${pinnedCells.size}件）`;
  $('pinned-list').replaceChildren(...Array.from(pinnedCells, ([key, target]) => pinnedCellRow(key, target)));
}
function pinnedCellRow(key: CellId, target: CellKey): HTMLLIElement {
  const row = el('li');
  const name = cellName(target.sheet, target.addr);
  const jump = button(name, () => go(target, { focusGrid: true }));
  jump.className = 'pin-jump';
  jump.title = name;
  const remove = button('', () => unpinCell(key));
  remove.className = 'icon-button unpin';
  remove.title = 'ピン留めを解除';
  remove.setAttribute('aria-label', `${name}のピン留めを解除`);
  row.append(jump, remove);
  const current = inspectedCell();
  const path = current && pinnedPath(target, current);
  if (path) row.append(path);
  return row;
}
$('pin-current').addEventListener('click', () => {
  const current = inspectedCell();
  if (current) togglePinnedCell(current);
});
