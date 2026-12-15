'use strict';
// The formula list's table: lines for cells and groups of cells with one formula shape, the pager and the keys.

/** The table's lines from the groups: a group of one is a plain line; an opened group lists its cells after it. */
function buildFormulaListEntries() {
  const entries: FormulaListEntry[] = [];
  const entryOf: number[] = [];
  formulaList.groups.forEach(({ members }, group) => {
    if (members.length === 1) {
      entryOf[members[0]!] = entries.push({ row: members[0]!, group, kind: 'cell' }) - 1;
      return;
    }
    const header = entries.push({ row: members[0]!, group, kind: 'group' }) - 1;
    const open = formulaList.expanded.has(group);
    for (const row of members) entryOf[row] = open ? entries.push({ row, group, kind: 'member' }) - 1 : header;
  });
  formulaList.entries = entries;
  formulaList.entryOf = entryOf;
}
function isFormulaGroupOpen(group: number): boolean {
  return formulaList.expanded.has(group);
}
/** Opens or closes a group, keeping the selected cell selected and the line in view. */
function setFormulaGroupOpen(group: number, open: boolean, focus = false) {
  if (isFormulaGroupOpen(group) === open || (formulaList.groups[group]?.members.length ?? 0) < 2) return;
  if (open) formulaList.expanded.add(group);
  else formulaList.expanded.delete(group);
  // Closing moves the selection to the group's line; opening keeps it on the group's line.
  const header = formulaList.entries.findIndex(entry => entry.kind === 'group' && entry.group === group);
  const keepHeader = formulaList.groupOf[formulaList.selected] === group;
  buildFormulaListEntries();
  if (keepHeader) {
    formulaList.selected = formulaList.groups[group]!.members[0]!;
    formulaList.active = header;
  } else formulaList.active = formulaList.entryOf[formulaList.selected] ?? -1;
  formulaList.scroll = readScroll($('formula-list-scroll'));
  formulaList.page = Math.max(0, Math.floor(formulaList.active / formulaListPageSize));
  renderFormulaListPage();
  if (focus) formulaList.buttons[formulaList.active % formulaListPageSize]?.focus({ preventScroll: true });
  revealFormulaListRow();
  if (formulaList.docked && keepHeader) {
    // Below the sheet the sheet moves with the selection: to the group's first cell, marking its range. Left
    // where it was, the list would follow it back into the group.
    const first = formulaList.rows[formulaList.selected]!;
    const label = formulaList.groups[group]!.label;
    go(state(first.sheet, first.addr), {
      record: false,
      reveal: true,
      range: label.includes(':') ? rect(label) : null,
    });
    return;
  }
  render();
}
function updateFormulaListReviewStatus() {
  const report = book.reportMode;
  const count = review.ready ? [...book.sheets.values()].reduce((n, s) => n + s.reviewByAddress.size, 0) : 0;
  // A report carries its findings or none; it cannot check again.
  const option = $('review-enabled').parentElement;
  if (option) option.hidden = report;
  ($('review-enabled') as HTMLInputElement).checked = review.enabled;
  $('formula-list-review-status').textContent = review.failed
    ? 'チェックできませんでした。もう一度お試しください。'
    : review.pending
      ? '数式のずれ：チェック中…'
      : review.ready && review.enabled
        ? count
          ? '数式のずれ：' + formulaCountText(count) + '件'
          : '数式のずれ：候補なし'
        : report
          ? '数式のずれ：このHTMLには未収録'
          : '';
}
/** The review was turned on or off, or its findings came: flagged values join or leave the list. */
function refreshFormulaListReview() {
  updateFormulaListReviewStatus();
  if (!formulaList.inventory) return;
  const sheet = formulaSheetSelect.value;
  const column = formulaColumnSelect.value;
  const external = formulaExternalSelect.value;
  refreshFormulaSheets((formulaList.inventory = buildFormulaInventory(book.sheets.values())), formulaList.scopeSheet);
  formulaSheetSelect.value = sheet;
  refreshFormulaColumns();
  formulaColumnSelect.value = column;
  refreshFormulaExternals(formulaList.inventory);
  formulaExternalSelect.value = external;
  const keep = formulaList.open || formulaList.docked ? inspectedCell() : formulaList.rows[formulaList.selected];
  filterFormulaList(keep ?? undefined);
}
function renderFormulaListPage() {
  const start = formulaList.page * formulaListPageSize;
  const end = Math.min(formulaList.entries.length, start + formulaListPageSize);
  formulaList.buttons = [];
  const fragment = formulaList.entries.slice(start, end).map((entry, i) => formulaListTableRow(entry, start + i));
  $('formula-list-rows').replaceChildren(...fragment);
  markFormulaListRow();
  renderFormulaListPager(start, end);
  setScroll($('formula-list-scroll'), formulaList.scroll);
}
function renderFormulaListPager(start: number, end: number) {
  const lines = formulaList.entries.length;
  const cells = formulaList.rows.length;
  const range = formulaCountText(start + 1) + '〜' + formulaCountText(end);
  // Lines and cells differ once neighbouring cells share a line.
  $('formula-list-count').textContent = !cells
    ? '0件'
    : lines === cells
      ? range + '件 / ' + formulaCountText(cells) + '件'
      : range + '行 / ' + formulaCountText(lines) + '行（数式' + formulaCountText(cells) + '件）';
  // The pager's row shows only when there is another page; the count sits with the filters.
  $('formula-list-pager').hidden = lines <= formulaListPageSize;
  // One sheet's formulas need no sheet column.
  $('formula-list-table').className = 'formula-list-table' + (formulaListSheet() ? ' one-sheet' : '');
  $('formula-list-empty').hidden = cells > 0;
  $('formula-list-empty').textContent = !formulaList.inventory?.total
    ? 'このブックに数式はありません。'
    : followsCurrentSheet() && !formulaList.inventory.sheets.get(formulaList.scopeSheet)?.rows.length
      ? 'このシートに数式はありません。シートで「全シート」を選ぶとブック全体を表示します。'
      : '条件に一致する数式はありません。';
  ($('formula-list-prev') as HTMLButtonElement).disabled = start === 0;
  ($('formula-list-next') as HTMLButtonElement).disabled = end >= lines;
}
function formulaListTableRow(entry: FormulaListEntry, index: number): HTMLTableRowElement {
  const row = formulaList.rows[entry.row]!;
  const group = formulaList.groups[entry.group]!;
  const isGroup = entry.kind === 'group';
  const tr = el('tr');
  const select = button(isGroup ? group.label : row.addr, () => chooseFormulaListEntry(index));
  select.setAttribute(
    'aria-label',
    isGroup
      ? cellName(row.sheet, group.label) + '（同じ形の数式' + group.members.length + '件）の詳細を表示、Enterでシートへ'
      : cellName(row.sheet, row.addr) + ' の詳細を表示、Enterでシートへ',
  );
  formulaList.buttons.push(select);
  tr.addEventListener('click', e => {
    if (e.target !== select && e.target !== toggle) chooseFormulaListEntry(index, true);
  });
  select.addEventListener('keydown', e => handleFormulaListKey(e, entry, index));
  const address = el('td');
  let toggle: HTMLButtonElement | null = null;
  if (isGroup) {
    const open = isFormulaGroupOpen(entry.group);
    toggle = button('', () => setFormulaGroupOpen(entry.group, !open, true));
    toggle.className = 'formula-group-toggle';
    toggle.tabIndex = -1;
    toggle.setAttribute('aria-expanded', String(open));
    toggle.setAttribute('aria-label', group.label + 'の' + group.members.length + '件を' + (open ? '閉じる' : '開く'));
    toggle.title = open ? '1行にまとめる（←）' : '1件ずつ表示（→）';
    select.setAttribute('aria-expanded', String(open));
    const count = el('span', group.members.length + '件');
    count.className = 'formula-group-count';
    address.append(toggle, select, count);
    tr.className = 'formula-list-group';
  } else {
    address.append(select);
    if (entry.kind === 'member') tr.className = 'formula-list-member';
  }
  tr.append(textCell(row.sheet), address, ...formulaListDetailCells(entry));
  return tr;
}
/** Up and Down move through the lines, Right and Left open and close a group; Enter opens the cell on its sheet. */
function handleFormulaListKey(e: KeyboardEvent, entry: FormulaListEntry, index: number) {
  if (e.key === 'ArrowUp' || e.key === 'ArrowDown') {
    e.preventDefault();
    chooseFormulaListEntry(index + (e.key === 'ArrowDown' ? 1 : -1), true);
  } else if ((e.key === 'ArrowRight' || e.key === 'ArrowLeft') && entry.kind !== 'cell') {
    e.preventDefault();
    const open = e.key === 'ArrowRight';
    if (entry.kind === 'member' && !open) {
      setFormulaGroupOpen(entry.group, false, true);
    } else if (entry.kind === 'group') setFormulaGroupOpen(entry.group, open, true);
  } else if (e.key === 'Enter') {
    e.preventDefault();
    const row = formulaList.rows[entry.row]!;
    const group = formulaList.groups[entry.group]!;
    const bounds = entry.kind === 'group' && group.label.includes(':') ? rect(group.label) : null;
    go(state(row.sheet, row.addr), { focusGrid: true, range: bounds });
  }
}
/**
 * The saved value, the formula, which takes the rest of the width, and what needs checking at the right end.
 * A group shows its first formula and its cells' issues.
 */
function formulaListDetailCells(entry: FormulaListEntry): HTMLTableCellElement[] {
  const row = formulaList.rows[entry.row]!;
  const formula = textCell(row.shown || '（数式なし）', 'formula-list-equation');
  if (entry.kind !== 'group') {
    const value = textCell(display(row.item), 'formula-list-value');
    return [value, formula, statusCell(formulaListIssues(row))];
  }
  const counts = new Map<string, number>();
  for (const member of formulaList.groups[entry.group]!.members)
    for (const issue of formulaListIssues(formulaList.rows[member]!)) counts.set(issue, (counts.get(issue) ?? 0) + 1);
  const value = el('td');
  value.className = 'formula-list-value';
  return [value, formula, statusCell([...counts].map(([issue, count]) => issue + ' ' + count + '件'))];
}
function statusCell(issues: readonly string[]): HTMLTableCellElement {
  const status = el('td', issues.join('・'));
  if (issues.length) {
    status.className = 'formula-list-warning';
    status.title = status.textContent!;
  }
  return status;
}
/** A cell whose full text shows as a tooltip when it is cut off. */
function textCell(text: string, className?: string): HTMLTableCellElement {
  const td = el('td', text);
  td.title = text;
  if (className) td.className = className;
  return td;
}
function markFormulaListRow() {
  const active = formulaList.active - formulaList.page * formulaListPageSize;
  // Below the sheet the list marks the sheet's cell, so a typed cell elsewhere leaves no line marked.
  const selected = formulaList.rows[formulaList.selected];
  const shown = !formulaList.docked || (!!selected && !!nav.current && sameFormulaCell(selected, nav.current));
  const rows = $('formula-list-rows').children;
  formulaList.buttons.forEach((b, i) => {
    b.tabIndex = i === active ? 0 : -1;
    b.setAttribute('aria-pressed', String(shown && i === active));
    rows[i]?.setAttribute('data-selected', String(shown && i === active));
  });
  searchNavigation.render();
}
function sameFormulaCell(a: CellKey, b: CellKey): boolean {
  return cellId(a.sheet, a.addr) === cellId(b.sheet, b.addr);
}
$('formula-list-prev').addEventListener('click', () =>
  chooseFormulaListEntry((formulaList.page - 1) * formulaListPageSize, true),
);
$('formula-list-next').addEventListener('click', () =>
  chooseFormulaListEntry((formulaList.page + 1) * formulaListPageSize, true),
);
