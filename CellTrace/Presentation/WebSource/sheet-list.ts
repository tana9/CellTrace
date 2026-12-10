'use strict';
// The sheet list, like Excel's "Activate" dialog: every sheet in order, filterable by name, one click to jump.

interface SheetListEntry {
  name: string;
  current: boolean;
  /** The sheet holds the selected cell's sources. */
  referenced: boolean;
  /** The sheet holds formulas that refer to the selected cell. */
  dependent: boolean;
  hidden: boolean;
}

/**
 * Marks a sheet tab or list item: hidden in Excel (an icon and muted text) and/or holding the selected cell's
 * sources or dependents (a dot). The label spells both out for screen readers.
 */
function markSheetButton(
  button: HTMLElement,
  sheet: { name: string; hidden: boolean; referenced: boolean; dependent: boolean },
) {
  const marks = [
    sheet.hidden ? 'hidden-sheet' : '',
    sheet.referenced ? 'has-reference' : '',
    sheet.dependent ? 'has-dependent' : '',
  ].filter(Boolean);
  if (marks.length) button.className = [button.className, ...marks].filter(Boolean).join(' ');
  const notes = [
    sheet.hidden ? '非表示シート' : '',
    sheet.referenced ? '参照元あり' : '',
    sheet.dependent ? '影響先あり' : '',
  ].filter(Boolean);
  if (notes.length) button.setAttribute('aria-label', sheet.name + '（' + notes.join('・') + '）');
  const titles = [
    sheet.hidden ? 'Excel では非表示のシートです。' : '',
    sheet.referenced ? '選択セルがこのシートを参照しています。右の参照元から該当範囲へ移動できます。' : '',
    sheet.dependent ? 'このシートに選択セルを参照する数式があります。右の影響先から移動できます。' : '',
  ].filter(Boolean);
  if (titles.length) button.title = titles.join('\n');
}

/** The sheets whose name contains the filter (case and width ignored), in workbook order. */
function filterSheetList(entries: readonly SheetListEntry[], filter: string): SheetListEntry[] {
  const query = filter.trim().normalize('NFKC').toLowerCase();
  return query ? entries.filter(entry => entry.name.normalize('NFKC').toLowerCase().includes(query)) : [...entries];
}

function installSheetList(
  toggle: HTMLButtonElement,
  panel: HTMLElement,
  filter: HTMLInputElement,
  list: HTMLElement,
  entries: () => SheetListEntry[],
  open: (name: string) => void,
) {
  let shown: SheetListEntry[] = [];
  const items = () => [...list.children].filter((item): item is HTMLButtonElement => item instanceof HTMLElement);

  function render() {
    shown = filterSheetList(entries(), filter.value);
    list.replaceChildren(...(shown.length ? shown.map(listItem) : [el('p', '一致するシートはありません。')]));
  }
  function listItem(entry: SheetListEntry) {
    const item = button(entry.name, () => choose(entry.name));
    item.className = 'sheet-list-item';
    item.setAttribute('aria-current', String(entry.current));
    markSheetButton(item, entry);
    return item;
  }
  function show() {
    filter.value = '';
    render();
    panel.hidden = false;
    toggle.setAttribute('aria-expanded', 'true');
    filter.focus();
  }
  function hide(returnFocus: boolean) {
    if (panel.hidden) return;
    panel.hidden = true;
    toggle.setAttribute('aria-expanded', 'false');
    if (returnFocus) toggle.focus();
  }
  function choose(name: string) {
    hide(false);
    open(name);
  }
  function moveFocus(from: number, step: number) {
    const all = items();
    if (!all.length) return;
    all[Math.max(0, Math.min(all.length - 1, from + step))]!.focus();
  }

  /** Escape closes; arrows, Home and End move through the list; Enter in the filter opens the first match. */
  function handleKey(e: KeyboardEvent): boolean {
    if (e.key === 'Escape') {
      hide(true);
      return true;
    }
    const all = items();
    const index = all.indexOf(e.target as HTMLButtonElement);
    if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
      // From the filter box, Down enters the list at the first sheet.
      moveFocus(index < 0 ? -1 : index, e.key === 'ArrowDown' ? 1 : -1);
      return true;
    }
    if (e.key === 'Home' || e.key === 'End') {
      if (index < 0) return false;
      moveFocus(e.key === 'Home' ? 0 : all.length - 1, 0);
      return true;
    }
    if (e.key === 'Enter' && e.target === filter) {
      if (shown[0]) choose(shown[0].name);
      return true;
    }
    return false;
  }

  toggle.addEventListener('click', () => (panel.hidden ? show() : hide(true)));
  filter.addEventListener('input', render);
  panel.addEventListener('keydown', e => {
    if (handleKey(e)) e.preventDefault();
  });
  // Close when focus moves elsewhere on the page (a click outside, Tab past the last sheet).
  panel.addEventListener('focusout', e => {
    const next = e.relatedTarget;
    if (!(next instanceof Node) || (!panel.contains(next) && next !== toggle)) hide(false);
  });
  return { show, hide };
}
