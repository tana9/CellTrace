'use strict';
// The formula list's filters: the sheet (or the sheet being viewed), the column, the text and the warnings.

/**
 * The sheet filter's value for the sheet being viewed, which the list follows from sheet to sheet. A colon
 * cannot be part of a sheet name, so it cannot be taken for one.
 */
const formulaCurrentSheet = ':current';
let formulaCurrentSheetOption: HTMLOptionElement | null = null;

/** The list starts on the sheet being viewed; 全シート and each sheet by name stay where they are chosen. */
function refreshFormulaSheets(inventory: FormulaInventory, current: string) {
  formulaCurrentSheetOption = formulaListOption(formulaCurrentSheet, '');
  formulaSheetSelect.replaceChildren(
    formulaCurrentSheetOption,
    formulaListOption('', '全シート（' + formulaCountText(inventory.total) + '件）'),
    ...[...inventory.sheets.values()].map(sheet =>
      formulaListOption(
        sheet.name,
        sheet.name + (sheet.hidden ? '［非表示］' : '') + '（' + formulaCountText(sheet.formulas) + '件）',
      ),
    ),
  );
  formulaSheetSelect.value = formulaCurrentSheet;
  setFormulaScopeSheet(current);
}
function setFormulaScopeSheet(name: string) {
  formulaList.scopeSheet = name;
  const count = formulaList.inventory?.sheets.get(name)?.formulas ?? 0;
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
/** The external filter's value for formulas that use any other workbook. */
const formulaAnyExternal = 'any';
/** The other workbooks the formulas use, with their counts in the whole workbook; hidden when there are none. */
function refreshFormulaExternals(inventory: FormulaInventory) {
  const label = (n: number) => book.externals.get(n)?.name ?? '[' + n + ']';
  const numbers = [...inventory.externals.keys()].sort((a, b) => label(a).localeCompare(label(b), 'ja') || a - b);
  $('formula-list-external-label').hidden = !numbers.length;
  formulaExternalSelect.replaceChildren(
    formulaListOption('', '指定なし'),
    formulaListOption(formulaAnyExternal, 'すべての外部ブック（' + formulaCountText(inventory.external) + '件）'),
    ...numbers.map(n => {
      const name = label(n);
      const folder = book.externals.get(n)?.folder;
      // Files of one name in different folders are told apart by the folder, or by the link's number without one.
      const shared = numbers.some(other => other !== n && label(other) === name);
      const where = shared ? '・' + (folder ?? '[' + n + ']') : '';
      const option = formulaListOption(
        String(n),
        (name.startsWith('[') ? name + ' ファイル名不明' : name) +
          where +
          '（' +
          formulaCountText(inventory.externals.get(n)!) +
          '件）',
      );
      if (folder) option.title = folder;
      return option;
    }),
  );
  formulaExternalSelect.value = '';
}
function usesExternal(row: FormulaListRow, external: string): boolean {
  const books = row.item.analysis?.externalBooks ?? [];
  return external === formulaAnyExternal ? books.length > 0 : books.includes(Number(external));
}
function formulaListIssues(row: FormulaListRow): string[] {
  const flags: string[] = [];
  if (row.item.valueType === 'Error') flags.push('数式エラー');
  if (row.item.valueState === 'missingCache') flags.push('未取得');
  const reasons = row.item.analysis?.unresolvedReferences ?? [];
  if (reasons.some(reason => traceGapKind(reason) !== 'external')) flags.push('参照未確定');
  else if (reasons.length) flags.push('外部ブック');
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
  /** A link number, formulaAnyExternal, or empty for every formula. */
  external: string;
}
/** The filters as the list's controls are set now. */
function formulaListFilter(): FormulaListFilter {
  return {
    sheet: formulaListSheet(),
    column: Number(formulaColumnSelect.value),
    query: foldFormulaQuery(formulaQuery.value.trim()),
    warningsOnly: formulaOnlyWarnings.checked,
    external: formulaExternalSelect.value,
  };
}
/** The rows that pass the sheet, column, other workbook, text and warnings filters. */
function matchingFormulaRows(inventory: FormulaInventory | null, filter: FormulaListFilter): FormulaListRow[] {
  const sheet = inventory?.sheets.get(filter.sheet);
  // A named sheet without formulas has no rows; only '' stands for every sheet.
  const groups = filter.sheet ? (sheet ? [sheet] : []) : (inventory?.sheets.values() ?? []);
  const rows: FormulaListRow[] = [];
  for (const group of groups)
    for (const row of group.rows) {
      if (filter.column && row.column !== filter.column) continue;
      if (filter.external && !usesExternal(row, filter.external)) continue;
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
    if (formulaList.open) resetCellDetail();
    renderFormulaListPage();
  } else {
    searchNavigation.render();
  }
}
/**
 * Opens the list on a formula cell and gives its line the focus. Filters that would hide the cell are cleared:
 * the list follows the cell's sheet again.
 */
function showCellInFormulaList(target: CellKey) {
  const item = cell(target.sheet, target.addr);
  if (!item?.formula && !(review.enabled && book.sheets.get(norm(target.sheet))?.reviewByAddress.has(target.addr)))
    return;
  showFormulaList();
  const id = cellId(target.sheet, target.addr);
  if (!formulaList.indexOf.has(id)) {
    formulaSheetSelect.value = formulaCurrentSheet;
    setFormulaScopeSheet(target.sheet);
    refreshFormulaColumns();
    formulaQuery.value = '';
    formulaOnlyWarnings.checked = false;
    formulaExternalSelect.value = '';
    formulaList.sheetBeforeExternal = null;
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
function applyFormulaFilters() {
  if (!formulaList.open && !formulaList.docked) return;
  filterFormulaList(formulaList.docked ? (nav.current ?? undefined) : undefined);
  render();
}
/** What a newly chosen sheet changes: the sheet 表示中のシート stands for and the columns. */
function formulaSheetChosen() {
  if (followsCurrentSheet() && nav.current) setFormulaScopeSheet(nav.current.sheet);
  refreshFormulaColumns();
}
formulaSheetSelect.addEventListener('change', () => {
  formulaList.sheetBeforeExternal = null;
  formulaSheetChosen();
  applyFormulaFilters();
});
formulaColumnSelect.addEventListener('change', applyFormulaFilters);
// The counts are the whole workbook's, so choosing a file shows every sheet; the sheet can then be narrowed again.
// Choosing none goes back to the sheet from before, unless another was chosen since.
formulaExternalSelect.addEventListener('change', () => {
  if (formulaExternalSelect.value && formulaSheetSelect.value) {
    formulaList.sheetBeforeExternal = formulaSheetSelect.value;
    formulaSheetSelect.value = '';
    formulaSheetChosen();
  } else if (!formulaExternalSelect.value && formulaList.sheetBeforeExternal !== null) {
    formulaSheetSelect.value = formulaList.sheetBeforeExternal;
    formulaList.sheetBeforeExternal = null;
    formulaSheetChosen();
  }
  applyFormulaFilters();
});
formulaQuery.addEventListener('input', applyFormulaFilters);
formulaOnlyWarnings.addEventListener('change', applyFormulaFilters);
