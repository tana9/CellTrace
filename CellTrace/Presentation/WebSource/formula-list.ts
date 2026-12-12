'use strict';
// Formula list: the workbook/sheet/column filters and a bounded review table. The rows come from formula-inventory.
// Neighbouring cells with one formula shape share a row that opens to list them one by one.

const formulaListPageSize = 100;
const formulaListFormatter = new Intl.NumberFormat('ja-JP');
let sheetDetail: Pick<typeof nav, 'mode' | 'traceView' | 'impactPage' | 'impactCache'> | null = null;
/** One line of the table: a cell on its own, a group of cells, or a cell of an opened group. */
interface FormulaListEntry {
  /** The cell the line selects: for a group, its first cell. */
  row: number;
  group: number;
  kind: 'cell' | 'group' | 'member';
}
/**
 * Where the list shows: not at all, below the sheet (choosing a line moves the sheet to its cell), or in place
 * of the sheet (choosing a line only shows its detail, and the sheet stays where it was).
 */
type FormulaListLayout = 'hidden' | 'docked' | 'full';
const formulaListFullSetting = localSetting('celltrace.formulaListFull');
const formulaList = {
  /** The list is shown in place of the sheet. */
  open: false,
  /** The list is shown below the sheet. */
  docked: false,
  /** Open the list in place of the sheet: the layout last chosen, and always in an exported report. */
  preferFull: formulaListFullSetting.load() === 'true',
  inventory: null as FormulaInventory | null,
  /** For each matching cell, its row. */
  indexOf: new Map<CellId, number>(),
  /** The matching formula cells in sheet order; F3 steps through these. */
  rows: [] as FormulaListRow[],
  groups: [] as FormulaListGroup[],
  /** For each row, its group. */
  groupOf: [] as number[],
  expanded: new Set<number>(),
  entries: [] as FormulaListEntry[],
  /** For each row, the line that shows it: its own, or its group's while the group is closed. */
  entryOf: [] as number[],
  /** The selected row (cell). */
  selected: -1,
  /** The highlighted line. */
  active: -1,
  page: 0,
  scroll: { top: 0, left: 0 },
  buttons: [] as HTMLButtonElement[],
  revealOnReturn: false,
  /** The sheet that 表示中のシート stands for now. */
  scopeSheet: '',
};
/**
 * The sheet filter's value for the sheet being viewed, which the list follows from sheet to sheet. A colon
 * cannot be part of a sheet name, so it cannot be taken for one.
 */
const formulaCurrentSheet = ':current';
let formulaCurrentSheetOption: HTMLOptionElement | null = null;

const formulaSheetSelect = $('formula-list-sheet') as HTMLSelectElement;
const formulaColumnSelect = $('formula-list-column') as HTMLSelectElement;
const formulaQuery = $('formula-list-search') as HTMLInputElement;
const formulaOnlyWarnings = $('formula-list-warnings') as HTMLInputElement;

function formulaListIsOpen(): boolean {
  return formulaList.open;
}
function inspectedCell(): CellKey | null {
  return formulaList.open ? (formulaList.rows[formulaList.selected] ?? null) : nav.current;
}
function formulaListIsDocked(): boolean {
  return formulaList.docked;
}
function setFormulaListLayout(layout: FormulaListLayout) {
  formulaList.open = layout === 'full';
  formulaList.docked = layout === 'docked';
  $('sheet-view').hidden = layout === 'full';
  $('formula-list-panel').hidden = layout === 'hidden';
  $('formula-dock-splitter').hidden = layout !== 'docked';
  if (layout === 'docked') {
    $('workspace').classList.add('formula-docked');
    refreshFormulaDock();
  } else $('workspace').classList.remove('formula-docked');
  // The open list closes from its own × button, so the button by the sheet tabs only opens it.
  $('workbook-view-formulas').hidden = layout !== 'hidden';
  const expand = $('formula-list-expand');
  expand.hidden = book.reportMode;
  expand.setAttribute('aria-pressed', String(layout === 'full'));
  expand.textContent = layout === 'full' ? '表と並べる' : '一覧を広げる';
  expand.title = layout === 'full' ? '表の下に一覧を表示' : '表を隠して一覧を広げる';
}
/** Leaves the list shown in place of the sheet: the sheet comes back and its detail panel with it. */
function hideFormulaList(): void {
  if (!formulaList.open) return;
  formulaList.scroll = readScroll($('formula-list-scroll'));
  setFormulaListLayout('hidden');
  restoreSheetDetail();
}
/** Closes the list in either layout. */
function closeFormulaList(): void {
  if (formulaList.open) hideFormulaList();
  else if (formulaList.docked) {
    formulaList.scroll = readScroll($('formula-list-scroll'));
    setFormulaListLayout('hidden');
  }
}
function resetFormulaList(): void {
  setFormulaListLayout('hidden');
  formulaList.indexOf = new Map();
  sheetDetail = null;
  formulaList.inventory = null;
  formulaList.rows = [];
  formulaList.groups = [];
  formulaList.groupOf = [];
  formulaList.expanded.clear();
  formulaList.entries = [];
  formulaList.entryOf = [];
  formulaList.selected = -1;
  formulaList.active = -1;
  formulaList.page = 0;
  formulaList.scroll = { top: 0, left: 0 };
  formulaList.buttons = [];
  formulaList.revealOnReturn = false;
  formulaList.scopeSheet = '';
  formulaCurrentSheetOption = null;
  formulaOnlyWarnings.checked = false;
  formulaQuery.value = '';
  formulaSheetSelect.replaceChildren();
  formulaColumnSelect.replaceChildren();
  $('formula-list-rows').replaceChildren();
  searchNavigation.render();
}
function formulaCountText(count: number): string {
  return formulaListFormatter.format(count);
}
function formulaListOption(value: string, label: string): HTMLOptionElement {
  const option = el('option', label);
  option.value = value;
  return option;
}
/** The list starts on the sheet being viewed; 全シート and each sheet by name stay where they are chosen. */
function refreshFormulaSheets(inventory: FormulaInventory, current: string) {
  formulaCurrentSheetOption = formulaListOption(formulaCurrentSheet, '');
  formulaSheetSelect.replaceChildren(
    formulaCurrentSheetOption,
    formulaListOption('', '全シート（' + formulaCountText(inventory.total) + '件）'),
    ...[...inventory.sheets.values()].map(sheet =>
      formulaListOption(
        sheet.name,
        sheet.name + (sheet.hidden ? '［非表示］' : '') + '（' + formulaCountText(sheet.rows.length) + '件）',
      ),
    ),
  );
  formulaSheetSelect.value = formulaCurrentSheet;
  setFormulaScopeSheet(current);
}
function setFormulaScopeSheet(name: string) {
  formulaList.scopeSheet = name;
  const count = formulaList.inventory?.sheets.get(name)?.rows.length ?? 0;
  if (formulaCurrentSheetOption)
    formulaCurrentSheetOption.textContent = '表示中のシート（' + name + '・' + formulaCountText(count) + '件）';
}
function followsCurrentSheet(): boolean {
  return formulaSheetSelect.value === formulaCurrentSheet;
}
/** The sheet the list shows, or '' for every sheet. */
function formulaListSheet(): string {
  return followsCurrentSheet() ? formulaList.scopeSheet : formulaSheetSelect.value;
}
/**
 * While the list follows the sheet being viewed, moving to another sheet shows that sheet's formulas. True when
 * the list was filtered again.
 */
function followFormulaScope(target: CellKey): boolean {
  if (!formulaList.inventory || !followsCurrentSheet() || formulaList.scopeSheet === target.sheet) return false;
  setFormulaScopeSheet(target.sheet);
  refreshFormulaColumns();
  filterFormulaList(target);
  return true;
}
function refreshFormulaColumns() {
  const sheet = formulaList.inventory?.sheets.get(formulaListSheet());
  const columns = sheet?.columns ?? formulaList.inventory?.allColumns ?? new Map<number, FormulaColumnCount>();
  formulaColumnSelect.replaceChildren(
    formulaListOption('', '全列'),
    ...[...columns]
      .sort(([a], [b]) => a - b)
      .map(([n, { count, first, last }]) => {
        const col = ab(n);
        const area = sheet ? '・' + col + first + (first === last ? '' : ':' + col + last) : '';
        return formulaListOption(String(n), col + '列（' + formulaCountText(count) + '件' + area + '）');
      }),
  );
  formulaColumnSelect.value = '';
}
/** Keeps the sheet view's reference panel to restore when the list closes; the list starts on sources. */
function saveSheetDetail() {
  saveTraceScroll();
  sheetDetail = { mode: nav.mode, traceView: nav.traceView, impactPage: nav.impactPage, impactCache: nav.impactCache };
  nav.mode = 'src';
  resetFormulaDetailNavigation();
}
function restoreSheetDetail() {
  if (sheetDetail) Object.assign(nav, sheetDetail);
  sheetDetail = null;
}
function showFormulaList(): void {
  if (!nav.current || formulaList.open || formulaList.docked) return;
  clearCellSearch();
  const full = formulaList.preferFull || book.reportMode;
  if (full) saveSheetDetail();
  setFormulaListLayout(full ? 'full' : 'docked');
  if (!formulaList.inventory) {
    // Built on first open: a workbook that never shows the list never pays for it.
    refreshFormulaSheets((formulaList.inventory = buildFormulaInventory(book.sheets.values())), here().sheet);
    refreshFormulaColumns();
    filterFormulaList(here());
  } else if (!followFormulaScope(here())) {
    renderFormulaListPage();
  }
  if (formulaList.revealOnReturn) {
    revealFormulaListRow();
    formulaList.revealOnReturn = false;
  }
  updateFormulaListReviewStatus();
  render();
}
function formulaListIssues(row: FormulaListRow): string[] {
  const flags: string[] = [];
  if (row.item.valueType === 'Error') flags.push('数式エラー');
  if (row.item.valueState === 'missingCache') flags.push('未取得');
  if (row.item.analysis?.unresolvedReferences?.length) flags.push('参照未確定');
  if (review.enabled && book.sheets.get(norm(row.sheet))?.reviewByAddress.has(row.addr)) flags.push('数式のずれ');
  return flags;
}
interface FormulaListFilter {
  sheet: string;
  /** 0 for every column. */
  column: number;
  /** Already folded with foldFormulaQuery; empty matches every row. */
  query: string;
  warningsOnly: boolean;
}
/** The filters as the list's controls are set now. */
function formulaListFilter(): FormulaListFilter {
  return {
    sheet: formulaListSheet(),
    column: Number(formulaColumnSelect.value),
    query: foldFormulaQuery(formulaQuery.value.trim()),
    warningsOnly: formulaOnlyWarnings.checked,
  };
}
/** The rows that pass the sheet, column, text and warnings filters. */
function matchingFormulaRows(inventory: FormulaInventory | null, filter: FormulaListFilter): FormulaListRow[] {
  const sheet = inventory?.sheets.get(filter.sheet);
  // A named sheet without formulas has no rows; only '' stands for every sheet.
  const groups = filter.sheet ? (sheet ? [sheet] : []) : (inventory?.sheets.values() ?? []);
  const rows: FormulaListRow[] = [];
  for (const group of groups)
    for (const row of group.rows) {
      if (filter.column && row.column !== filter.column) continue;
      if (filter.query && !row.searchText.includes(filter.query)) continue;
      if (filter.warningsOnly && !formulaListIssues(row).length) continue;
      rows.push(row);
    }
  return rows;
}
function filterFormulaList(keep?: CellKey) {
  const rows = (formulaList.rows = matchingFormulaRows(formulaList.inventory, formulaListFilter()));
  formulaList.indexOf = new Map(rows.map((row, i) => [cellId(row.sheet, row.addr), i]));
  formulaList.groups = groupFormulaRows(rows);
  formulaList.groupOf = [];
  formulaList.groups.forEach((group, g) => group.members.forEach(i => (formulaList.groupOf[i] = g)));
  formulaList.expanded.clear();
  const match = keep ? rows.findIndex(row => row.sheet === keep.sheet && row.addr === keep.addr) : -1;
  formulaList.selected = match < 0 ? (rows.length ? 0 : -1) : match;
  buildFormulaListEntries();
  formulaList.active = formulaList.entryOf[formulaList.selected] ?? -1;
  formulaList.page = Math.max(0, Math.floor(formulaList.active / formulaListPageSize));
  formulaList.scroll = { top: 0, left: 0 };
  if (formulaList.open || formulaList.docked) {
    if (formulaList.open) resetFormulaDetailNavigation();
    renderFormulaListPage();
  } else {
    searchNavigation.render();
  }
}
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
  $('formula-list-review-run').hidden = report || review.enabled || review.pending;
  $('formula-list-review-status').textContent = review.pending
    ? '数式のずれ：チェック中…'
    : review.ready && review.enabled
      ? '数式のずれ：チェック済み'
      : report
        ? '数式のずれ：このHTMLには未収録'
        : '';
}
function refreshFormulaListReview() {
  if (!formulaList.inventory) return;
  if (!formulaList.open && !formulaList.docked) {
    if (formulaOnlyWarnings.checked) filterFormulaList(formulaList.rows[formulaList.selected]);
    return;
  }
  updateFormulaListReviewStatus();
  if (formulaOnlyWarnings.checked) filterFormulaList(inspectedCell() ?? undefined);
  else {
    formulaList.scroll = readScroll($('formula-list-scroll'));
    renderFormulaListPage();
  }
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
  const formula = textCell(row.item.formula!, 'formula-list-equation');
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
/**
 * Below the sheet, the list follows the sheet: a formula cell chosen on the sheet becomes the list's line,
 * opening its group when the cell is not the group's first.
 */
function followSheetInFormulaList(target: CellKey) {
  if (!formulaList.docked) return;
  if (followFormulaScope(target)) {
    revealFormulaListRow();
    return;
  }
  const row = formulaList.indexOf.get(cellId(target.sheet, target.addr));
  if (row === undefined || row === formulaList.selected) {
    markFormulaListRow();
    return;
  }
  formulaList.selected = row;
  const group = formulaList.groupOf[row]!;
  if (formulaList.groups[group]!.members[0] !== row && !isFormulaGroupOpen(group)) {
    formulaList.expanded.add(group);
    buildFormulaListEntries();
  }
  formulaList.active = formulaList.entryOf[row]!;
  const page = Math.floor(formulaList.active / formulaListPageSize);
  formulaList.scroll = page === formulaList.page ? readScroll($('formula-list-scroll')) : { top: 0, left: 0 };
  formulaList.page = page;
  renderFormulaListPage();
  revealFormulaListRow();
}
function resetFormulaDetailNavigation() {
  nav.traceView = newTraceView();
  nav.impactPage = 0;
  nav.impactCache = null;
}
/** Selects a line: a group's line selects its first cell. */
function chooseFormulaListEntry(index: number, focus = false, reveal = focus) {
  const entry = formulaList.entries[index];
  if (!entry) return;
  showFormulaListLine(index, entry.row, focus, reveal);
}
/** Selects a cell, on its own line or its closed group's line. */
function chooseFormulaListRow(index: number, focus = false, reveal = focus) {
  if (index < 0 || index >= formulaList.rows.length) return;
  showFormulaListLine(formulaList.entryOf[index]!, index, focus, reveal);
}
function showFormulaListLine(line: number, row: number, focus: boolean, reveal: boolean) {
  if (formulaList.selected !== row) {
    formulaList.selected = row;
    resetFormulaDetailNavigation();
  }
  formulaList.active = line;
  const page = Math.floor(line / formulaListPageSize);
  if (formulaList.page !== page) {
    formulaList.page = page;
    formulaList.scroll = { top: 0, left: readScroll($('formula-list-scroll')).left };
    renderFormulaListPage();
  } else markFormulaListRow();
  const control = formulaList.buttons[line % formulaListPageSize];
  if (focus) control?.focus({ preventScroll: true });
  if (reveal) revealFormulaListRow();
  if (!formulaList.docked) {
    render();
    return;
  }
  // Below the sheet a line is a way to move on the sheet; a group's line marks the group's range there.
  const target = formulaList.rows[row]!;
  const entry = formulaList.entries[line];
  const label = entry?.kind === 'group' ? formulaList.groups[entry.group]!.label : '';
  go(state(target.sheet, target.addr), {
    record: false,
    reveal: true,
    range: label.includes(':') ? rect(label) : null,
  });
}
function revealFormulaListRow() {
  formulaList.buttons[formulaList.active % formulaListPageSize]?.scrollIntoView?.({
    block: 'nearest',
    inline: 'nearest',
  });
}
function hasFormulaMatchSearch(): boolean {
  return (
    !!formulaList.inventory &&
    (!!formulaQuery.value.trim() ||
      // Following the sheet being viewed is where the list starts, not a search to step through with F3.
      (!!formulaSheetSelect.value && !followsCurrentSheet()) ||
      !!formulaColumnSelect.value ||
      formulaOnlyWarnings.checked)
  );
}
function moveFormulaMatch(step: -1 | 1) {
  if (!hasFormulaMatchSearch()) return false;
  const index = formulaList.selected + step;
  const row = formulaList.rows[index];
  if (!row) return false;
  if (formulaList.open || formulaList.docked) {
    chooseFormulaListRow(index, false, true);
  } else {
    formulaList.selected = index;
    formulaList.active = formulaList.entryOf[index] ?? -1;
    formulaList.page = Math.floor(formulaList.active / formulaListPageSize);
    formulaList.revealOnReturn = true;
    searchNavigation.render();
    go(state(row.sheet, row.addr), { focusGrid: true });
  }
  return true;
}

function formulaSearchNavigation(): SearchNavigationState | null {
  if (!hasFormulaMatchSearch()) return null;
  return {
    kind: 'formula',
    query: formulaQuery.value.trim(),
    index: formulaList.selected,
    total: formulaList.rows.length,
    move: moveFormulaMatch,
  };
}
// The button hides while the list is open, so the focus moves into the list: to its line, or to the filters
// when no line matches.
$('workbook-view-formulas').addEventListener('click', () => {
  showFormulaList();
  if (!formulaList.open && !formulaList.docked) return;
  const line = formulaList.buttons[formulaList.active % formulaListPageSize];
  (line ?? formulaSheetSelect).focus({ preventScroll: true });
});
$('formula-list-open-cell').addEventListener('click', () => {
  const target = inspectedCell();
  if (formulaList.open && target) go(target, { focusGrid: true });
});
/** Switches between the list below the sheet and the list in place of the sheet, and remembers the choice. */
function setFormulaListFull(full: boolean) {
  if (full === formulaList.open || (!formulaList.open && !formulaList.docked)) return;
  formulaList.preferFull = full;
  formulaListFullSetting.save(String(full));
  formulaList.scroll = readScroll($('formula-list-scroll'));
  if (full) {
    // The list's own selection starts at the sheet's cell, as when the list is opened.
    saveSheetDetail();
    setFormulaListLayout('full');
    renderFormulaListPage();
    render();
    return;
  }
  restoreSheetDetail();
  setFormulaListLayout('docked');
  renderFormulaListPage();
  // The sheet moves to the line chosen in the full list.
  const target = formulaList.rows[formulaList.selected];
  if (target) go(state(target.sheet, target.addr), { record: false, reveal: true });
  else render();
}
$('formula-list-expand').addEventListener('click', () => setFormulaListFull(!formulaList.open));
/** Closes the list from inside it; the focus goes to the button that opens it again. */
function closeFormulaListFromPanel() {
  if (!formulaList.open && !formulaList.docked) return;
  closeFormulaList();
  render();
  $('workbook-view-formulas').focus();
}
$('formula-list-close').addEventListener('click', closeFormulaListFromPanel);
// Escape on a line closes the list, as it closes the other panels.
$('formula-list-rows').addEventListener('keydown', e => {
  if (e.key !== 'Escape') return;
  e.preventDefault();
  closeFormulaListFromPanel();
});
/**
 * Opens the list on a formula cell and gives its line the focus. Filters that would hide the cell are cleared:
 * the list follows the cell's sheet again.
 */
function showCellInFormulaList(target: CellKey) {
  if (!cell(target.sheet, target.addr)?.formula) return;
  showFormulaList();
  const id = cellId(target.sheet, target.addr);
  if (!formulaList.indexOf.has(id)) {
    formulaSheetSelect.value = formulaCurrentSheet;
    setFormulaScopeSheet(target.sheet);
    refreshFormulaColumns();
    formulaQuery.value = '';
    formulaOnlyWarnings.checked = false;
    filterFormulaList(target);
  }
  const row = formulaList.indexOf.get(id);
  if (row === undefined) return;
  if (formulaList.docked) {
    followSheetInFormulaList(target);
    render();
  } else chooseFormulaListRow(row);
  formulaList.buttons[formulaList.active % formulaListPageSize]?.focus({ preventScroll: true });
  revealFormulaListRow();
}
/**
 * The rectangle filled with the cell's formula shape, as the list groups it: E4:E8. Null when the cell stands
 * alone or its group is not a rectangle.
 */
function sameShapeRange(target: CellKey): string | null {
  if (cell(target.sheet, target.addr)?.formulaShape == null) return null;
  const sheet = book.sheets.get(norm(target.sheet));
  if (!sheet) return null;
  const rows = formulaList.inventory?.sheets.get(sheet.name)?.rows ?? formulaRows(sheet);
  const index = rows.findIndex(row => row.addr === target.addr);
  const group = groupFormulaRows(rows).find(g => g.members.includes(index));
  return group && group.members.length > 1 && group.label.includes(':') ? group.label : null;
}
function applyFormulaFilters() {
  if (!formulaList.open && !formulaList.docked) return;
  filterFormulaList(formulaList.docked ? (nav.current ?? undefined) : undefined);
  render();
}
formulaSheetSelect.addEventListener('change', () => {
  if (followsCurrentSheet() && nav.current) setFormulaScopeSheet(nav.current.sheet);
  refreshFormulaColumns();
  applyFormulaFilters();
});
formulaColumnSelect.addEventListener('change', applyFormulaFilters);
formulaQuery.addEventListener('input', applyFormulaFilters);
formulaOnlyWarnings.addEventListener('change', applyFormulaFilters);
$('formula-list-prev').addEventListener('click', () =>
  chooseFormulaListEntry((formulaList.page - 1) * formulaListPageSize, true),
);
$('formula-list-next').addEventListener('click', () =>
  chooseFormulaListEntry((formulaList.page + 1) * formulaListPageSize, true),
);
$('formula-list-review-run').addEventListener('click', () => {
  ($('review-enabled') as HTMLInputElement).checked = true;
  setFormulaReview(true);
});
