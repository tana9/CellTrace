'use strict';
// Formula list: the workbook/sheet/column filters and a bounded review table. The rows come from formula-inventory.

const formulaListPageSize = 100;
const formulaListFormatter = new Intl.NumberFormat('ja-JP');
let sheetDetail: Pick<typeof nav, 'mode' | 'traceView' | 'impactPage' | 'impactCache'> | null = null;
const formulaList = {
  open: false,
  inventory: null as FormulaInventory | null,
  rows: [] as FormulaListRow[],
  selected: -1,
  page: 0,
  scroll: { top: 0, left: 0 },
  buttons: [] as HTMLButtonElement[],
  revealOnReturn: false,
};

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
function setFormulaListVisible(show: boolean) {
  formulaList.open = show;
  $('sheet-view').hidden = show;
  $('formula-list-panel').hidden = !show;
  $('workbook-view-formulas').setAttribute('aria-pressed', String(show));
  $('workbook-view-sheet').setAttribute('aria-pressed', String(!show));
}
function hideFormulaList(): void {
  if (!formulaList.open) return;
  formulaList.scroll = readScroll($('formula-list-scroll'));
  setFormulaListVisible(false);
  restoreSheetDetail();
}
function resetFormulaList(): void {
  setFormulaListVisible(false);
  sheetDetail = null;
  formulaList.inventory = null;
  formulaList.rows = [];
  formulaList.selected = -1;
  formulaList.page = 0;
  formulaList.scroll = { top: 0, left: 0 };
  formulaList.buttons = [];
  formulaList.revealOnReturn = false;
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
function refreshFormulaSheets(inventory: FormulaInventory) {
  formulaSheetSelect.replaceChildren(
    formulaListOption('', '全シート（' + formulaCountText(inventory.total) + '件）'),
    ...[...inventory.sheets.values()].map(sheet =>
      formulaListOption(
        sheet.name,
        sheet.name + (sheet.hidden ? '［非表示］' : '') + '（' + formulaCountText(sheet.rows.length) + '件）',
      ),
    ),
  );
  formulaSheetSelect.value = '';
}
function refreshFormulaColumns() {
  const sheet = formulaList.inventory?.sheets.get(formulaSheetSelect.value);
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
  if (!nav.current || formulaList.open) return;
  clearCellSearch();
  saveSheetDetail();
  setFormulaListVisible(true);
  if (!formulaList.inventory) {
    // Built on first open: a workbook that never shows the list never pays for it.
    refreshFormulaSheets((formulaList.inventory = buildFormulaInventory(book.sheets.values())));
    refreshFormulaColumns();
    filterFormulaList(here());
  } else {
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
    sheet: formulaSheetSelect.value,
    column: Number(formulaColumnSelect.value),
    query: foldFormulaQuery(formulaQuery.value.trim()),
    warningsOnly: formulaOnlyWarnings.checked,
  };
}
/** The rows that pass the sheet, column, text and warnings filters. */
function matchingFormulaRows(inventory: FormulaInventory | null, filter: FormulaListFilter): FormulaListRow[] {
  const sheet = inventory?.sheets.get(filter.sheet);
  const groups = sheet ? [sheet] : (inventory?.sheets.values() ?? []);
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
  const match = keep ? rows.findIndex(row => row.sheet === keep.sheet && row.addr === keep.addr) : -1;
  formulaList.selected = match < 0 ? (rows.length ? 0 : -1) : match;
  formulaList.page = Math.max(0, Math.floor(formulaList.selected / formulaListPageSize));
  formulaList.scroll = { top: 0, left: 0 };
  if (formulaList.open) {
    resetFormulaDetailNavigation();
    renderFormulaListPage();
  } else {
    searchNavigation.render();
  }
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
  if (!formulaList.open) {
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
  const end = Math.min(formulaList.rows.length, start + formulaListPageSize);
  formulaList.buttons = [];
  const fragment = formulaList.rows.slice(start, end).map((row, i) => formulaListTableRow(row, start + i));
  $('formula-list-rows').replaceChildren(...fragment);
  markFormulaListRow();
  renderFormulaListPager(start, end);
  setScroll($('formula-list-scroll'), formulaList.scroll);
}
function renderFormulaListPager(start: number, end: number) {
  const total = formulaList.rows.length;
  $('formula-list-count').textContent = total
    ? formulaCountText(start + 1) + '〜' + formulaCountText(end) + '件 / ' + formulaCountText(total) + '件'
    : '0件';
  $('formula-list-empty').hidden = total > 0;
  $('formula-list-empty').textContent = formulaList.inventory?.total
    ? '条件に一致する数式はありません。'
    : 'このブックに数式はありません。';
  ($('formula-list-prev') as HTMLButtonElement).disabled = start === 0;
  ($('formula-list-next') as HTMLButtonElement).disabled = end >= total;
}
function formulaListTableRow(row: FormulaListRow, index: number): HTMLTableRowElement {
  const tr = el('tr');
  const select = button(row.addr, () => chooseFormulaListRow(index));
  select.setAttribute('aria-label', cellName(row.sheet, row.addr) + ' の詳細を表示、Enterでシートへ');
  formulaList.buttons.push(select);
  tr.addEventListener('click', e => {
    if (e.target !== select) chooseFormulaListRow(index, true);
  });
  select.addEventListener('keydown', e => handleFormulaListKey(e, row, index));
  const address = el('td');
  address.append(select);
  tr.append(textCell(row.sheet), address, ...formulaListDetailCells(row));
  return tr;
}
/** Up and Down move through the list; Enter opens the cell on its sheet. */
function handleFormulaListKey(e: KeyboardEvent, row: FormulaListRow, index: number) {
  if (e.key === 'ArrowUp' || e.key === 'ArrowDown') {
    e.preventDefault();
    chooseFormulaListRow(index + (e.key === 'ArrowDown' ? 1 : -1), true);
  } else if (e.key === 'Enter') {
    e.preventDefault();
    go(state(row.sheet, row.addr), { focusGrid: true });
  }
}
/** The formula, its saved value and what needs checking. */
function formulaListDetailCells(row: FormulaListRow): HTMLTableCellElement[] {
  const formula = textCell(row.item.formula!, 'formula-list-equation');
  const value = textCell(display(row.item), 'formula-list-value');
  const issues = formulaListIssues(row);
  const status = el('td', issues.join('・'));
  if (issues.length) {
    status.className = 'formula-list-warning';
    status.title = status.textContent!;
  }
  return [formula, value, status];
}
/** A cell whose full text shows as a tooltip when it is cut off. */
function textCell(text: string, className?: string): HTMLTableCellElement {
  const td = el('td', text);
  td.title = text;
  if (className) td.className = className;
  return td;
}
function markFormulaListRow() {
  const active = formulaList.selected - formulaList.page * formulaListPageSize;
  const rows = $('formula-list-rows').children;
  formulaList.buttons.forEach((b, i) => {
    b.tabIndex = i === active ? 0 : -1;
    b.setAttribute('aria-pressed', String(i === active));
    rows[i]?.setAttribute('data-selected', String(i === active));
  });
  searchNavigation.render();
}
function resetFormulaDetailNavigation() {
  nav.traceView = newTraceView();
  nav.impactPage = 0;
  nav.impactCache = null;
}
function chooseFormulaListRow(index: number, focus = false, reveal = focus) {
  if (index < 0 || index >= formulaList.rows.length) return;
  if (formulaList.selected !== index) {
    formulaList.selected = index;
    resetFormulaDetailNavigation();
  }
  const page = Math.floor(index / formulaListPageSize);
  if (formulaList.page !== page) {
    formulaList.page = page;
    formulaList.scroll = { top: 0, left: readScroll($('formula-list-scroll')).left };
    renderFormulaListPage();
  } else markFormulaListRow();
  const control = formulaList.buttons[index % formulaListPageSize];
  if (focus) control?.focus({ preventScroll: true });
  if (reveal) revealFormulaListRow();
  render();
}
function revealFormulaListRow() {
  formulaList.buttons[formulaList.selected % formulaListPageSize]?.scrollIntoView?.({
    block: 'nearest',
    inline: 'nearest',
  });
}
function hasFormulaMatchSearch(): boolean {
  return (
    !!formulaList.inventory &&
    (!!formulaQuery.value.trim() ||
      !!formulaSheetSelect.value ||
      !!formulaColumnSelect.value ||
      formulaOnlyWarnings.checked)
  );
}
function moveFormulaMatch(step: -1 | 1) {
  if (!hasFormulaMatchSearch()) return false;
  const index = formulaList.selected + step;
  const row = formulaList.rows[index];
  if (!row) return false;
  if (formulaList.open) {
    chooseFormulaListRow(index, false, true);
  } else {
    formulaList.selected = index;
    formulaList.page = Math.floor(index / formulaListPageSize);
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
$('workbook-view-formulas').addEventListener('click', showFormulaList);
$('workbook-view-sheet').addEventListener('click', () => {
  if (!formulaList.open) return;
  hideFormulaList();
  render();
});
$('formula-list-open-cell').addEventListener('click', () => {
  const target = inspectedCell();
  if (formulaList.open && target) go(target, { focusGrid: true });
});
function applyFormulaFilters() {
  if (!formulaList.open) return;
  filterFormulaList();
  render();
}
formulaSheetSelect.addEventListener('change', () => {
  refreshFormulaColumns();
  applyFormulaFilters();
});
formulaColumnSelect.addEventListener('change', applyFormulaFilters);
formulaQuery.addEventListener('input', applyFormulaFilters);
formulaOnlyWarnings.addEventListener('change', applyFormulaFilters);
$('formula-list-prev').addEventListener('click', () =>
  chooseFormulaListRow((formulaList.page - 1) * formulaListPageSize, true),
);
$('formula-list-next').addEventListener('click', () =>
  chooseFormulaListRow((formulaList.page + 1) * formulaListPageSize, true),
);
$('formula-list-review-run').addEventListener('click', () => {
  ($('review-enabled') as HTMLInputElement).checked = true;
  setFormulaReview(true);
});
