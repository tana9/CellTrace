'use strict';
// Moving between cells and sheets, with back/forward history.

// ---- Navigation -----------------------------------------------------------------------------

function snapshot(): NavigationSnapshot {
  saveTraceScroll();
  return {
    current: here(),
    origin: nav.origin ?? here(),
    mode: nav.mode,
    emphasis: nav.emphasis,
    traceView: nav.traceView,
    impactPage: nav.impactPage,
    grid: readScroll($('sheet-scroll')),
    page: readScroll(document.scrollingElement),
  };
}
function pushHistory(stack: NavigationSnapshot[], entry: NavigationSnapshot) {
  stack.push(entry);
  if (stack.length > historyLimit) stack.shift();
}
function go(
  next: CellKey,
  { range = null, setOrigin = false, focusGrid = false, record = true, reveal = false }: GoOptions = {},
) {
  const name = sheetKey(next.sheet);
  if (!name) return;
  closeNavigationHistory();
  const fromFormulaList = formulaListIsOpen();
  hideFormulaList();
  const sheet = book.sheets.get(norm(name))!;
  next = state(name, selectionAddress(next.addr, sheet.merges));
  const from = here();
  const changed = cellId(next.sheet, next.addr) !== cellId(from.sheet, from.addr);
  const rangeChanged = (range?.addr ?? null) !== (nav.emphasis?.addr ?? null);
  const addHistory = record && (changed || rangeChanged);
  recordMove(addHistory, changed);
  if (setOrigin) nav.origin = next;
  if (changed) resetCellDetail();
  nav.current = next;
  nav.emphasis = range;
  closeCellSearch();
  render({ focusGrid, announceJump: focusGrid && (addHistory || (record && fromFormulaList)), revealGrid: reveal });
}
// Keeps the place being left in the back history, or only its trace scroll when the move is not recorded.
function recordMove(addHistory: boolean, changed: boolean) {
  if (addHistory) pushHistory(nav.back, snapshot());
  else saveTraceScroll();
  // Grid clicks and arrow moves don't add entries, but can still fork the journey.
  if (changed || addHistory) nav.forward = [];
}
// A new cell starts with a closed trace and the first page of its impact.
function resetCellDetail() {
  nav.traceView = newTraceView();
  nav.impactPage = 0;
  nav.impactCache = null;
}
/** Starts navigation over at the given cell: no history, no expanded tree, the sources tab. */
function resetNavigation(start: CellKey) {
  nav.current = nav.origin = start;
  closeNavigationHistory();
  nav.back = [];
  nav.forward = [];
  nav.lastAddress = new Map();
  nav.traceView = newTraceView();
  nav.mode = 'src';
  nav.emphasis = null;
  nav.impactPage = 0;
  nav.impactCache = null;
}
/** The reference panel's state for one cell: which tab shows, the tree's branches and the page of impacts. */
type CellDetail = Pick<typeof nav, 'mode' | 'traceView' | 'impactPage' | 'impactCache'>;
/** Sets the reference panel aside, as the formula list does while it shows its own cells, and starts it on sources. */
function setCellDetailAside(): CellDetail {
  saveTraceScroll();
  const aside = { mode: nav.mode, traceView: nav.traceView, impactPage: nav.impactPage, impactCache: nav.impactCache };
  nav.mode = 'src';
  resetCellDetail();
  return aside;
}
function restoreCellDetail(detail: CellDetail) {
  Object.assign(nav, detail);
}
/** Shows the reference tree, with the cells this many steps from the selected cell open at first. */
function showReferenceTree(openDepth?: number) {
  saveTraceScroll();
  nav.mode = 'trace';
  if (openDepth !== undefined) nav.traceView.openDepth = openDepth;
  render();
}
function navigateHistory(from: NavigationSnapshot[], to: NavigationSnapshot[], steps = 1) {
  if (steps < 1 || steps > from.length) return;
  closeNavigationHistory();
  hideFormulaList();
  pushHistory(to, snapshot());
  // Carry intermediate entries to the opposite stack without rendering each intermediate cell.
  for (let passed = 1; passed < steps; passed++) pushHistory(to, from.pop()!);
  const target = from.pop()!;
  restoreSnapshot(target);
  closeCellSearch();
  render({ focusGrid: true, viewport: target, announceJump: true });
}
function restoreSnapshot(target: NavigationSnapshot) {
  nav.current = target.current;
  nav.origin = target.origin;
  nav.mode = target.mode;
  nav.emphasis = target.emphasis;
  nav.traceView = target.traceView;
  nav.impactPage = target.impactPage;
}

function setReferenceMode(next: ReferenceMode) {
  if (nav.mode === next) return;
  saveTraceScroll();
  nav.mode = next;
  render();
}
/** Turns the reference tree to follow the cell's dependents or its sources, starting closed again. */
function setTraceDirection(dependents: boolean) {
  if (Boolean(nav.traceView.dependents) === dependents) return;
  nav.traceView = newTraceView(dependents);
  render();
}
function openSheet(sheet: SheetDto, focusGrid = false) {
  go(state(sheet.name, nav.lastAddress.get(sheet.name) ?? sheet.cells[0]?.address ?? 'A1'), { focusGrid });
}
/** The selected cell, which the app offers as the place an exported report opens on; null before a workbook shows. */
function selectedCellForReport(): ReportStartCell | null {
  return nav.current ? { sheet: nav.current.sheet, address: nav.current.addr } : null;
}
function switchSheet(step: number) {
  if (!nav.current || ![-1, 1].includes(step)) return false;
  const ordered = [...book.sheets.values()];
  const position = ordered.findIndex(sheet => sheet.name === nav.current!.sheet) + step;
  const target = ordered[position];
  if (!target) return false;
  openSheet(target, true);
  return true;
}
