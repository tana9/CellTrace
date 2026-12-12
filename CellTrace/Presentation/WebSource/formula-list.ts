'use strict';
// Choosing in the formula list: its line follows the sheet's cell and the sheet follows its line; F3 steps through
// a search's matches.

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
