'use strict';
// The formula list's state: what it shows, its controls, and starting over for a new workbook.
// The other formula-list scripts read and change this state; the rows come from formula-inventory.

const formulaListPageSize = 100;
const formulaListFormatter = new Intl.NumberFormat('ja-JP');
/** One line of the table: a cell on its own, a group of cells, or a cell of an opened group. */
interface FormulaListEntry {
  /** The cell the line selects: for a group, its first cell. */
  row: number;
  group: number;
  kind: 'cell' | 'group' | 'member';
}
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
  /** The sheet choice that choosing another workbook replaced with 全シート, to go back to; null when there is none. */
  sheetBeforeExternal: null as string | null,
};

const formulaSheetSelect = $('formula-list-sheet') as HTMLSelectElement;
const formulaColumnSelect = $('formula-list-column') as HTMLSelectElement;
const formulaExternalSelect = $('formula-list-external') as HTMLSelectElement;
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
  formulaList.sheetBeforeExternal = null;
  formulaCurrentSheetOption = null;
  formulaOnlyWarnings.checked = false;
  formulaQuery.value = '';
  formulaSheetSelect.replaceChildren();
  formulaColumnSelect.replaceChildren();
  formulaExternalSelect.replaceChildren();
  formulaExternalSelect.value = '';
  $('formula-list-external-label').hidden = true;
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
