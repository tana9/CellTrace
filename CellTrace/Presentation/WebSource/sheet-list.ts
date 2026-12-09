'use strict';
// The sheet list, like Excel's "Activate" dialog: every sheet in order, filterable by name, one click to jump.

interface SheetListEntry {
  name: string;
  label: string;
  current: boolean;
  referenced: boolean;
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
    list.replaceChildren(
      ...(shown.length
        ? shown.map(entry => {
            const item = button(entry.label, () => choose(entry.name));
            item.className = 'sheet-list-item' + (entry.referenced ? ' has-reference' : '');
            item.setAttribute('role', 'option');
            item.setAttribute('aria-selected', String(entry.current));
            if (entry.referenced) item.setAttribute('aria-label', entry.label + '（参照元あり）');
            return item;
          })
        : [el('p', '一致するシートはありません。')]),
    );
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

  toggle.addEventListener('click', () => (panel.hidden ? show() : hide(true)));
  filter.addEventListener('input', render);
  panel.addEventListener('keydown', e => {
    if (e.key === 'Escape') {
      e.preventDefault();
      hide(true);
      return;
    }
    const all = items();
    const index = all.indexOf(e.target as HTMLButtonElement);
    if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
      e.preventDefault();
      // From the filter box, Down enters the list at the first sheet.
      moveFocus(index < 0 ? -1 : index, e.key === 'ArrowDown' ? 1 : -1);
    } else if (e.key === 'Home' || e.key === 'End') {
      if (index < 0) return;
      e.preventDefault();
      moveFocus(e.key === 'Home' ? 0 : all.length - 1, 0);
    } else if (e.key === 'Enter' && e.target === filter) {
      e.preventDefault();
      if (shown[0]) choose(shown[0].name);
    }
  });
  // Close when focus moves elsewhere on the page (a click outside, Tab past the last sheet).
  panel.addEventListener('focusout', e => {
    const next = e.relatedTarget;
    if (!(next instanceof Node) || (!panel.contains(next) && next !== toggle)) hide(false);
  });
  return { show, hide };
}
