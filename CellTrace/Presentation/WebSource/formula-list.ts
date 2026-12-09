'use strict';
// Formula inventory: workbook/sheet/column counts with a bounded review table.

interface FormulaListRow extends CellKey {
  item: CellDto;
  column: number;
  row: number;
  searchText: string;
}
interface FormulaColumnCount {
  count: number;
  first: number;
  last: number;
}
interface FormulaSheetRows {
  name: string;
  hidden: boolean;
  rows: FormulaListRow[];
  columns: Map<number, FormulaColumnCount>;
}
const formulaListPageSize = 100;
const formulaListFormatter = new Intl.NumberFormat('ja-JP');
let sheetDetail: Pick<typeof nav, 'mode' | 'traceView' | 'impactPage' | 'impactCache'> | null = null;
const formulaList = {
  open: false,
  sheets: null as Map<string, FormulaSheetRows> | null,
  allColumns: new Map<number, FormulaColumnCount>(),
  total: 0,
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
  if (sheetDetail) Object.assign(nav, sheetDetail);
  sheetDetail = null;
}
function resetFormulaList(): void {
  setFormulaListVisible(false);
  sheetDetail = null;
  formulaList.sheets = null;
  formulaList.allColumns.clear();
  formulaList.total = 0;
  formulaList.rows = [];
  formulaList.selected = -1;
  formulaList.page = 0;
  formulaList.scroll = { top: 0, left: 0 };
  formulaList.buttons = [];
  formulaOnlyWarnings.checked = false;
  formulaQuery.value = '';
  formulaSheetSelect.replaceChildren();
  formulaColumnSelect.replaceChildren();
  $('formula-list-rows').replaceChildren();
  formulaList.revealOnReturn = false;
  searchNavigation.render();
}
function countFormulaColumn(columns: Map<number, FormulaColumnCount>, row: FormulaListRow) {
  const item = columns.get(row.column);
  if (item) {
    item.count++;
    item.first = Math.min(item.first, row.row);
    item.last = Math.max(item.last, row.row);
  } else columns.set(row.column, { count: 1, first: row.row, last: row.row });
}
function buildFormulaInventory(): Map<string, FormulaSheetRows> {
  const inventory = new Map<string, FormulaSheetRows>();
  for (const sheet of book.sheets.values()) {
    const rows: FormulaListRow[] = [];
    const columns = new Map<number, FormulaColumnCount>();
    for (const item of sheet.cells) {
      if (!item.formula) continue;
      const position = pt(item.address);
      if (!position) continue;
      const row = {
        sheet: sheet.name,
        addr: position.addr,
        item,
        column: position.c,
        row: position.r,
        searchText: foldFormulaQuery(item.formula),
      };
      rows.push(row);
      countFormulaColumn(columns, row);
      countFormulaColumn(formulaList.allColumns, row);
    }
    rows.sort((a, b) => a.row - b.row || a.column - b.column);
    formulaList.total += rows.length;
    inventory.set(sheet.name, { name: sheet.name, hidden: sheet.isHidden === true, rows, columns });
  }
  return inventory;
}
function foldFormulaQuery(text: string): string {
  return text.normalize('NFKC').toLowerCase();
}
function formulaCountText(count: number): string {
  return formulaListFormatter.format(count);
}
function formulaListOption(value: string, label: string): HTMLOptionElement {
  const option = el('option', label);
  option.value = value;
  return option;
}
function refreshFormulaColumns() {
  const sheet = formulaList.sheets?.get(formulaSheetSelect.value);
  const columns = sheet?.columns ?? formulaList.allColumns;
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
function showFormulaList(): void {
  if (!nav.current || formulaList.open) return;
  clearCellSearch();
  saveTraceScroll();
  sheetDetail = { mode: nav.mode, traceView: nav.traceView, impactPage: nav.impactPage, impactCache: nav.impactCache };
  nav.mode = 'src';
  resetFormulaDetailNavigation();
  setFormulaListVisible(true);
  if (!formulaList.sheets) {
    const inventory = (formulaList.sheets = buildFormulaInventory());
    formulaSheetSelect.replaceChildren(
      formulaListOption('', '全シート（' + formulaCountText(formulaList.total) + '件）'),
      ...[...inventory.values()].map(sheet =>
        formulaListOption(
          sheet.name,
          sheet.name + (sheet.hidden ? '［非表示］' : '') + '（' + formulaCountText(sheet.rows.length) + '件）',
        ),
      ),
    );
    formulaSheetSelect.value = '';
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
function filterFormulaList(keep?: CellKey) {
  const query = foldFormulaQuery(formulaQuery.value.trim());
  const sheet = formulaList.sheets?.get(formulaSheetSelect.value);
  const column = Number(formulaColumnSelect.value);
  const groups = sheet ? [sheet] : (formulaList.sheets?.values() ?? []);
  const rows: FormulaListRow[] = [];
  for (const group of groups)
    for (const row of group.rows) {
      if (column && row.column !== column) continue;
      if (query && !row.searchText.includes(query)) continue;
      if (formulaOnlyWarnings.checked && !formulaListIssues(row).length) continue;
      rows.push(row);
    }
  formulaList.rows = rows;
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
  if (!formulaList.sheets) return;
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
  const total = formulaList.rows.length;
  $('formula-list-count').textContent = total
    ? formulaCountText(start + 1) + '〜' + formulaCountText(end) + '件 / ' + formulaCountText(total) + '件'
    : '0件';
  $('formula-list-empty').hidden = total > 0;
  $('formula-list-empty').textContent = formulaList.total
    ? '条件に一致する数式はありません。'
    : 'このブックに数式はありません。';
  ($('formula-list-prev') as HTMLButtonElement).disabled = start === 0;
  ($('formula-list-next') as HTMLButtonElement).disabled = end >= total;
  setScroll($('formula-list-scroll'), formulaList.scroll);
}
function formulaListTableRow(row: FormulaListRow, index: number): HTMLTableRowElement {
  const tr = el('tr');
  const select = button(row.addr, () => chooseFormulaListRow(index));
  select.setAttribute('aria-label', id(row.sheet, row.addr) + ' の詳細を表示、Enterでシートへ');
  formulaList.buttons.push(select);
  tr.addEventListener('click', e => {
    if (e.target !== select) chooseFormulaListRow(index, true);
  });
  select.addEventListener('keydown', e => {
    if (e.key === 'ArrowUp' || e.key === 'ArrowDown') {
      e.preventDefault();
      chooseFormulaListRow(index + (e.key === 'ArrowDown' ? 1 : -1), true);
    } else if (e.key === 'Enter') {
      e.preventDefault();
      go(state(row.sheet, row.addr), { focusGrid: true });
    }
  });
  const address = el('td');
  address.append(select);
  const sheet = el('td', row.sheet);
  sheet.title = row.sheet;
  const formula = el('td', row.item.formula!);
  formula.title = formula.textContent!;
  formula.className = 'formula-list-equation';
  const value = el('td', display(row.item));
  value.title = value.textContent!;
  value.className = 'formula-list-value';
  const issues = formulaListIssues(row);
  const status = el('td', issues.join('・'));
  if (issues.length) {
    status.className = 'formula-list-warning';
    status.title = status.textContent!;
  }
  tr.append(sheet, address, formula, value, status);
  return tr;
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
    !!formulaList.sheets &&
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
