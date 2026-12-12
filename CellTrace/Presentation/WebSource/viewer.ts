'use strict';
// Page wiring: the controls' handlers and the search that F3 steps through. Loaded after the other viewer scripts.

const searchNavigation = new SearchNavigation(() => cellSearchNavigation() ?? formulaSearchNavigation());

// Skip links between the sheet and the cell details, for keyboard and screen reader users.
$('jump-to-detail').addEventListener('click', () => {
  const heading = $('detail-title');
  heading.scrollIntoView({ block: 'start' });
  heading.focus({ preventScroll: true });
});
$('jump-to-grid').addEventListener('click', () => {
  const selected = $('grid').querySelector<HTMLButtonElement>('.cell[tabindex="0"]');
  if (!selected) return;
  selected.focus({ preventScroll: true });
  keepCellVisible($('sheet-scroll'), $('grid') as HTMLTableElement, selected);
});
/** The sheet list's entries: every sheet, marking the current one and the ones holding highlighted cells. */
function sheetListEntries() {
  const current = nav.current?.sheet;
  const highlight = currentGridHighlight();
  return [...book.sheets.values()].map(sheet => ({
    name: sheet.name,
    current: sheet.name === current,
    referenced: highlight.sourceSheets.has(sheet.name),
    dependent: highlight.dependentSheets.has(sheet.name),
    hidden: sheet.isHidden === true,
  }));
}
/** Redraws the grid at most once a frame when the window or the sheet area changes size. */
function watchGridSize() {
  if (typeof ResizeObserver === 'undefined') return;
  let pendingFrame = 0;
  const scheduleGridResize = () => {
    if (pendingFrame) return;
    pendingFrame = requestAnimationFrame(() => {
      pendingFrame = 0;
      if (!formulaListIsOpen()) resizeCurrentGrid();
    });
  };
  const gridObserver = new ResizeObserver(scheduleGridResize);
  gridObserver.observe($('sheet-scroll'));
  window.addEventListener('resize', scheduleGridResize);
}

installPanelSplitter($('workspace'), $('panel-splitter'), $('detail-panel'));
installFormulaDockSplitter($('workspace'), $('formula-dock-splitter'));
const sheetList = installSheetList(
  $('sheet-list-toggle') as HTMLButtonElement,
  $('sheet-list'),
  $('sheet-list-filter') as HTMLInputElement,
  $('sheet-list-items'),
  sheetListEntries,
  name => {
    const sheet = book.sheets.get(norm(name));
    if (sheet) openSheet(sheet, true);
  },
);
// Like Excel's right-click on the sheet navigation, a right-click on the tabs opens the full list.
$('tabs').addEventListener('contextmenu', e => {
  e.preventDefault();
  sheetList.show();
});
installCellCopy(() => {
  const current = inspectedCell();
  return current ? { ...current, cell: cell(current.sheet, current.addr) } : null;
}, reportStatus);
watchGridSize();
$('sources').addEventListener('click', () => setReferenceMode('src'));
$('trace').addEventListener('click', () => setReferenceMode('trace'));
$('impact').addEventListener('click', () => setReferenceMode('impact'));
renderHighlightToggles();
for (const kind of ['sources', 'dependents'] as const)
  $('legend-' + kind).addEventListener('click', () => {
    setHighlightShown(kind, !highlightShown[kind]);
    renderHighlightToggles();
    if (nav.current) render();
  });
$('origin').addEventListener('click', () => {
  if (nav.origin) go(nav.origin, { focusGrid: true });
});
$('back').addEventListener('click', () => navigateHistory(nav.back, nav.forward));
$('forward').addEventListener('click', () => navigateHistory(nav.forward, nav.back));
