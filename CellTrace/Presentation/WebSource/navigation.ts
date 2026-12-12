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
  render(focusGrid, null, focusGrid && (addHistory || (record && fromFormulaList)), reveal);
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
  render(true, target, true);
}
function restoreSnapshot(target: NavigationSnapshot) {
  nav.current = target.current;
  nav.origin = target.origin;
  nav.mode = target.mode;
  nav.emphasis = target.emphasis;
  nav.traceView = target.traceView;
  nav.impactPage = target.impactPage;
}
function renderHistoryControls() {
  $('back').disabled = !nav.back.length;
  $('forward').disabled = !nav.forward.length;
  $('history-toggle').disabled = !nav.back.length && !nav.forward.length;
}

function closeNavigationHistory(restoreFocus = false) {
  const panel = $('history-panel');
  if (panel.hidden) return;
  panel.hidden = true;
  $('history-toggle').setAttribute('aria-expanded', 'false');
  if (restoreFocus) $('history-toggle').focus({ preventScroll: true });
  panel.replaceChildren();
}

function historyGroup(label: string, from: NavigationSnapshot[], to: NavigationSnapshot[]) {
  const group = el('div');
  group.className = 'history-section';
  group.setAttribute('role', 'group');
  group.setAttribute('aria-label', label);
  const heading = el('p', label);
  heading.setAttribute('aria-hidden', 'true');
  const entries = Array.from(from)
    .reverse()
    .map((entry, index) => {
      const name = cellName(entry.current.sheet, entry.emphasis?.addr ?? entry.current.addr);
      const item = button(name, () => navigateHistory(from, to, index + 1));
      item.title = name;
      return item;
    });
  group.append(heading, ...entries);
  return { group, first: entries[0] };
}

$('history-toggle').addEventListener('click', () => {
  if (!$('history-panel').hidden) closeNavigationHistory(true);
  else openNavigationHistory();
});

/** Lists where back and forward lead, nearest first, and focuses the first entry. */
function openNavigationHistory() {
  const panel = $('history-panel');
  if (!nav.back.length && !nav.forward.length) return;
  const groups = [
    ...(nav.back.length ? [historyGroup('戻る先', nav.back, nav.forward)] : []),
    ...(nav.forward.length ? [historyGroup('進む先', nav.forward, nav.back)] : []),
  ];
  panel.replaceChildren(...groups.map(entry => entry.group));
  panel.hidden = false;
  $('history-toggle').setAttribute('aria-expanded', 'true');
  groups[0]?.first?.focus({ preventScroll: true });
}

function dismissHistoryOutside(target: EventTarget | null) {
  if (!$('history-panel').hidden && target instanceof HTMLElement && !$('history-controls').contains(target)) {
    closeNavigationHistory();
  }
}

document.addEventListener('pointerdown', e => dismissHistoryOutside(e.target));
document.addEventListener('focusin', e => dismissHistoryOutside(e.target));

function setReferenceMode(next: ReferenceMode) {
  if (nav.mode === next) return;
  saveTraceScroll();
  nav.mode = next;
  render();
}
function openSheet(sheet: SheetDto, focusGrid = false) {
  go(state(sheet.name, nav.lastAddress.get(sheet.name) ?? sheet.cells[0]?.address ?? 'A1'), { focusGrid });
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
/** Ctrl+G (Excel's Go To) and Ctrl+F (Find) both lead to the address and search box. */
function focusSearchField(goTo: boolean) {
  if (formulaListIsOpen() && goTo) {
    hideFormulaList();
    render();
  }
  const field = (formulaListIsOpen() ? $('formula-list-search') : $('address')) as HTMLInputElement;
  field.focus();
  field.select();
}
/** Page-wide shortcuts; returns whether the key was handled. */
function handleViewerShortcut(e: KeyboardEvent): boolean {
  if (e.key === 'Escape' && !$('history-panel').hidden) {
    closeNavigationHistory(true);
    return true;
  }
  if (!nav.current || e.altKey || e.metaKey) return false;
  if (e.key === 'F3' && !e.ctrlKey && searchNavigation.active) {
    searchNavigation.move(e.shiftKey ? -1 : 1);
    return true;
  }
  if (!e.ctrlKey || e.shiftKey) return false;
  const key = e.key.toLowerCase();
  if (key === 'g' || key === 'f') {
    focusSearchField(key === 'g');
    return true;
  }
  if (e.key !== 'PageUp' && e.key !== 'PageDown') return false;
  switchSheet(e.key === 'PageUp' ? -1 : 1);
  return true;
}
document.addEventListener(
  'keydown',
  e => {
    if (!e.isComposing && handleViewerShortcut(e)) e.preventDefault();
  },
  true,
);
