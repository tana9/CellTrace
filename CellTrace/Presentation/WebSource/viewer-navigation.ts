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
function go(next: CellKey, { range = null, setOrigin = false, focusGrid = false, record = true }: GoOptions = {}) {
  const name = sheetKey(next.sheet);
  if (!name) return;
  const sheet = book.sheets.get(norm(name))!;
  next = state(name, selectionAddress(next.addr, sheet.merges));
  const from = here();
  const changed = id(next.sheet, next.addr) !== id(from.sheet, from.addr);
  const rangeChanged = (range?.addr ?? null) !== (nav.emphasis?.addr ?? null);
  const addHistory = record && (changed || rangeChanged);
  if (addHistory) pushHistory(nav.back, snapshot());
  else saveTraceScroll();
  // Grid clicks and arrow moves don't add entries, but can still fork the journey.
  if (changed || addHistory) nav.forward = [];
  if (setOrigin) nav.origin = next;
  if (changed) {
    nav.traceView = newTraceView();
    nav.impactPage = 0;
    nav.impactCache = null;
  }
  nav.current = next;
  nav.emphasis = range;
  closeCellSearch();
  render(focusGrid);
}
function navigateHistory(from: NavigationSnapshot[], to: NavigationSnapshot[]) {
  const target = from.pop();
  if (!target) return;
  pushHistory(to, snapshot());
  nav.current = target.current;
  nav.origin = target.origin;
  nav.mode = target.mode;
  nav.emphasis = target.emphasis;
  nav.traceView = target.traceView;
  nav.impactPage = target.impactPage;
  closeCellSearch();
  render(true, target);
}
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
document.addEventListener(
  'keydown',
  e => {
    if (!nav.current || !e.ctrlKey || e.altKey || e.metaKey || e.shiftKey || e.isComposing) return;
    // Ctrl+G (Excel's Go To) and Ctrl+F (Find) both lead to the address and search box.
    if (e.key === 'g' || e.key === 'G' || e.key === 'f' || e.key === 'F') {
      e.preventDefault();
      const field = $('address') as HTMLInputElement;
      field.focus();
      field.select();
      return;
    }
    if (e.key !== 'PageUp' && e.key !== 'PageDown') return;
    e.preventDefault();
    switchSheet(e.key === 'PageUp' ? -1 : 1);
  },
  true,
);
