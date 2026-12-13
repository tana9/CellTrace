'use strict';
// The sheet cell's right-click menu: shortcuts to what the detail panel and the formula list do. The detail panel's
// コピー button opens the same menu with its copy lines only.

interface CellMenuItem {
  label: string;
  hint?: string;
  disabled?: boolean;
  run: () => void;
}

const cellMenu = $('cell-menu');
/** The button the menu was opened from, which gets the focus back; null when opened on a cell. */
let cellMenuOpener: HTMLElement | null = null;

/** The copy lines: the address shown, so what is copied is plain before choosing. */
function copyMenuItems(target: CellKey): CellMenuItem[] {
  const item = cell(target.sheet, target.addr);
  return [
    { label: '値をコピー', hint: 'Ctrl+C', run: () => void copySelectedCell('value') },
    {
      label: '番地をコピー',
      hint: excelReference(target.sheet, target.addr),
      run: () => void copySelectedCell('address'),
    },
    { label: '数式をコピー', disabled: !item?.formula, run: () => void copySelectedCell('formula') },
  ];
}

/** The menu's lines for a cell, in groups; an empty group list draws nothing. */
function cellMenuGroups(target: CellKey): CellMenuItem[][] {
  const item = cell(target.sheet, target.addr);
  const pinned = pinnedCells.has(cellId(target.sheet, target.addr));
  const range = item?.formula ? sameShapeRange(target) : null;
  const formulaGroup: CellMenuItem[] = [
    {
      label: '数式一覧でこの数式を表示',
      disabled: !item?.formula,
      run: () => showCellInFormulaList(target),
    },
  ];
  if (range)
    formulaGroup.push({
      label: '同じ形の数式（' + range + '）を強調',
      run: () => go(target, { range: rect(range), focusGrid: true, record: false }),
    });
  return [
    copyMenuItems(target),
    [{ label: pinned ? 'ピン留めを解除' : 'ピン留め', run: () => togglePinnedCell(target) }],
    [
      { label: '参照元を表示', run: () => setReferenceMode('src') },
      { label: '影響先を表示', run: () => setReferenceMode('impact') },
    ],
    formulaGroup,
  ];
}

function cellMenuItems(): HTMLButtonElement[] {
  return [...cellMenu.children].filter(
    (item): item is HTMLButtonElement => item instanceof HTMLElement && item.getAttribute('role') === 'menuitem',
  );
}

/** Opens the menu for the selected cell at a point on screen, with its first line focused. */
function showCellMenu(
  target: CellKey,
  x: number,
  y: number,
  groups: CellMenuItem[][] = cellMenuGroups(target),
  opener: HTMLElement | null = null,
) {
  cellMenuOpener = opener;
  opener?.setAttribute('aria-expanded', 'true');
  const lines: HTMLElement[] = [];
  for (const group of groups) {
    if (lines.length) {
      const rule = el('div');
      rule.className = 'cell-menu-separator';
      rule.setAttribute('role', 'separator');
      lines.push(rule);
    }
    for (const entry of group) {
      const line = button(entry.label, () => {
        hideCellMenu(true);
        entry.run();
      });
      line.setAttribute('role', 'menuitem');
      line.tabIndex = -1;
      if (entry.disabled) line.disabled = true;
      if (entry.hint) {
        const hint = el('span', entry.hint);
        hint.className = 'cell-menu-hint';
        line.append(hint);
      }
      lines.push(line);
    }
  }
  cellMenu.replaceChildren(...lines);
  cellMenu.setAttribute('aria-label', cellName(target.sheet, target.addr) + 'の操作');
  cellMenu.hidden = false;
  // Kept inside the window: a menu near the right or bottom edge opens to the left or above.
  const width = cellMenu.offsetWidth || 0,
    height = cellMenu.offsetHeight || 0,
    right = globalThis.innerWidth ?? 0,
    bottom = globalThis.innerHeight ?? 0;
  // Opened from a button, it lines up with the button's right edge, which x then gives.
  cellMenu.style.left = Math.max(4, opener || x + width > right - 4 ? x - width : x) + 'px';
  cellMenu.style.top = Math.max(4, y + height > bottom - 4 ? y - height : y) + 'px';
  cellMenuItems()
    .find(item => !item.disabled)
    ?.focus();
}

/** Closes the menu; the focus goes back to the sheet's selected cell when it was in the menu. */
function hideCellMenu(returnFocus: boolean) {
  if (cellMenu.hidden) return;
  cellMenu.hidden = true;
  cellMenu.replaceChildren();
  const opener = cellMenuOpener;
  cellMenuOpener = null;
  opener?.setAttribute('aria-expanded', 'false');
  if (returnFocus) (opener ?? selectedGridButton())?.focus({ preventScroll: true });
}

function selectedGridButton(): HTMLButtonElement | null {
  return grid?.cells.find(c => c.button.getAttribute('aria-selected') === 'true')?.button ?? null;
}

/** Up and Down move through the lines, Home and End to the ends; Escape and Tab close the menu. */
function handleCellMenuKey(e: KeyboardEvent) {
  const items = cellMenuItems().filter(item => !item.disabled);
  const index = items.indexOf(e.target as HTMLButtonElement);
  let next = -1;
  if (e.key === 'ArrowDown') next = (index + 1) % items.length;
  else if (e.key === 'ArrowUp') next = (index - 1 + items.length) % items.length;
  else if (e.key === 'Home') next = 0;
  else if (e.key === 'End') next = items.length - 1;
  else if (e.key === 'Escape' || e.key === 'Tab') {
    // Escape closes only the menu, not the panels the page's own Escape would close.
    e.preventDefault();
    e.stopPropagation();
    hideCellMenu(true);
    return;
  } else return;
  e.preventDefault();
  items[next]?.focus();
}

/**
 * A right-click on a cell selects it, as in Excel, and opens the menu at the pointer. The menu key and
 * Shift+F10 open it under the selected cell.
 */
function openCellMenuFrom(e: MouseEvent) {
  const target = e.target instanceof HTMLElement ? (e.target.closest?.('button') ?? e.target) : null;
  const gridCell = target ? grid?.cells.find(c => c.button === target) : undefined;
  if (!gridCell || !nav.current) return;
  e.preventDefault();
  const sheet = nav.current.sheet;
  if (gridCell.button.getAttribute('aria-selected') !== 'true')
    go(state(sheet, gridCell.label), { focusGrid: true, record: false });
  const fromKeyboard = e.button !== 2 || (e.clientX === 0 && e.clientY === 0);
  const box = selectedGridButton()?.getBoundingClientRect?.();
  showCellMenu(here(), fromKeyboard && box ? box.left + 8 : e.clientX, fromKeyboard && box ? box.bottom : e.clientY);
}

$('grid').addEventListener('contextmenu', openCellMenuFrom);
cellMenu.addEventListener('keydown', handleCellMenuKey);
// A click elsewhere, focus moving away, scrolling or resizing the window closes the menu.
cellMenu.addEventListener('focusout', e => {
  const next = e.relatedTarget;
  if (!(next instanceof HTMLElement) || !cellMenu.contains(next)) hideCellMenu(false);
});
document.addEventListener('mousedown', e => {
  if (!(e.target instanceof HTMLElement) || !cellMenu.contains(e.target)) hideCellMenu(false);
});
globalThis.addEventListener?.('resize', () => hideCellMenu(false));
document.addEventListener('scroll', () => hideCellMenu(false), true);

// The detail panel's コピー button: the copy lines, under the button. A press while the menu is open from it closes it.
const copyMenuButton = $('copy-menu');
let copyMenuWasOpen = false;
copyMenuButton.addEventListener('mousedown', () => {
  copyMenuWasOpen = !cellMenu.hidden && cellMenuOpener === copyMenuButton;
});
copyMenuButton.addEventListener('click', () => {
  const wasOpen = copyMenuWasOpen;
  copyMenuWasOpen = false;
  if (wasOpen || !nav.current) return;
  const box = copyMenuButton.getBoundingClientRect?.();
  showCellMenu(nav.current, box?.right ?? 0, box?.bottom ?? 0, [copyMenuItems(nav.current)], copyMenuButton);
});
