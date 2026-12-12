'use strict';
// Loading a workbook, rendering the inspected cell and page wiring. Loaded after the other viewer scripts.

const searchNavigation = new SearchNavigation(() => cellSearchNavigation() ?? formulaSearchNavigation());

// ---- Loading a workbook ---------------------------------------------------------------------

function loadWorkbook(data: WorkbookDto, revision = 0, report?: { includeReview: boolean }, keepPosition = false) {
  if (!Array.isArray(data?.sheets) || data.sheets.length === 0) throw Error('表示できるワークシートがありません。');
  // Reloading the same file (after it was saved again) keeps the user on the same sheet and cell.
  const previous = keepPosition ? nav.current : null;
  book.reportMode = report !== undefined;
  book.revision = revision;
  review.enabled = review.ready = report?.includeReview === true;
  review.pending = false;
  resetSessionUi();
  resetFormulaList();
  const maximumDigitWidth = measureMaximumDigitWidth(data.defaultFontName ?? 'Calibri', data.defaultFontSize ?? 11);
  book.sheets = prepareSheets(data.sheets, report?.includeReview === true, maximumDigitWidth);
  book.index = indexFormulas(data.sheets);
  book.dependents = null;
  resetNavigation(startCell(book.sheets.values().next().value!, previous));
  showWorkspace();
  if (review.ready) updateCheckStatus();
  grid = null;
  render();
  return true;
}
function resetSessionUi() {
  $('formula-result-pattern').hidden = book.reportMode && !review.enabled;
  const reviewOption = $('review-enabled') as HTMLInputElement;
  if (reviewOption.parentElement) reviewOption.parentElement.hidden = book.reportMode;
  reviewOption.checked = false;
  $('check-status').textContent = '';
  $('formula-preview-help').removeAttribute('open');
  clearPinnedCells();
  formulaResults.reset();
  clearCellSearch();
}
function showWorkspace() {
  $('welcome').hidden = true;
  $('workspace').hidden = false;
  $('drop-cue-text').textContent = 'ここに Excel ブックをドロップして切り替え';
}
function prepareSheets(
  sheets: readonly SheetDto[],
  includeReview: boolean,
  maximumDigitWidth: number,
): Map<string, ViewerSheet> {
  return new Map(
    sheets.map(s => [
      norm(s.name),
      {
        ...s,
        map: new Map(s.cells.map(c => [c.address, c])),
        merges: s.mergedRanges
          .map(r => rect(split(r)[1]))
          .filter((range): range is NonNullable<typeof range> => range !== null),
        columnWidthRanges: (s.columnWidths ?? []).map(range => ({
          firstColumn: range.firstColumn,
          lastColumn: range.lastColumn,
          width: excelColumnWidthToPixels(range.width, maximumDigitWidth, false),
          isHidden: range.isHidden,
        })),
        defaultColumnWidthPx:
          s.defaultColumnWidth === undefined
            ? defaultColumnWidth
            : excelColumnWidthToPixels(s.defaultColumnWidth, maximumDigitWidth, !s.defaultColumnWidthIsOpenXml),
        widths: new Map<number, number>(),
        reviewByAddress: new Map<string, FormulaReviewDto>(
          (includeReview ? (s.reviewFindings ?? []) : []).map(finding => [finding.address, finding]),
        ),
      },
    ]),
  );
}
/** Every formula's references, with the targets its INDIRECT calls had when saved (read from book.sheets). */
function indexFormulas(sheets: readonly SheetDto[]): Map<CellId, IndexedFormula> {
  const index = new Map<CellId, IndexedFormula>();
  const sheetName = (name: string) => book.sheets.get(norm(name))?.name ?? null;
  for (const s of sheets)
    for (const c of s.cells) {
      if (!c.analysis) continue;
      const indirect = c.analysis.operands?.some(o => o.indirect)
        ? indirectReferences(c.analysis, cell, { sheet: s.name, sheetName })
        : [];
      const refs = indirect.length ? [...c.analysis.refs, ...indirect] : c.analysis.refs;
      index.set(cellId(s.name, c.address), { sheet: s.name, addr: c.address, ...c.analysis, refs, order: index.size });
    }
  return index;
}
/** The kept cell when reloading the same file; otherwise the first sheet's first formula, or its first cell. */
function startCell(first: ViewerSheet, previous: CellKey | null): CellKey {
  const kept = previous && book.sheets.get(norm(previous.sheet));
  if (kept) return state(kept.name, selectionAddress(previous.addr, kept.merges));
  const firstAddress = first.cells.find(c => c.formula)?.address ?? first.cells[0]?.address ?? 'A1';
  return state(first.name, selectionAddress(firstAddress, first.merges));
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

// ---- Rendering ------------------------------------------------------------------------------

function render(focusGrid = false, viewport: NavigationSnapshot | null = null, announceJump = false) {
  renderHistoryControls();
  const target = inspectedCell();
  $('inspector-body').hidden = !target;
  $('formula-list-no-detail').hidden = !!target;
  $('formula-list-open-cell').hidden = !formulaListIsOpen() || !target;
  $('jump-to-grid').hidden = formulaListIsOpen() || !target;
  if (!target) {
    sourcePreview.clear();
    return;
  }
  const { sheet, addr } = target;
  if (!formulaListIsOpen()) nav.lastAddress.set(sheet, addr);
  const point = pt(addr),
    sheetData = book.sheets.get(norm(sheet));
  if (!point || !sheetData) return;
  const relationship = book.index.get(cellId(sheet, addr)) ?? { refs: [], warnings: [] };
  renderSelection(sheet, addr, cell(sheet, addr), relationship.refs);
  renderReviewDetail(sheet, review.enabled ? sheetData.reviewByAddress.get(addr) : undefined, openReviewCell);
  const selection = formulaListIsOpen() ? null : drawCurrentGrid(sheetData, point);
  if (focusGrid && selection) {
    selection.focus({ preventScroll: true });
    if (!viewport) keepCellVisible($('sheet-scroll'), $('grid'), selection);
  }
  renderReferences(sheet, point, relationship);
  if (viewport) restoreViewport(viewport);
  if (announceJump && selection) selection.className += ' jump-target';
}
function restoreViewport(viewport: NavigationSnapshot) {
  setScroll($('sheet-scroll'), viewport.grid);
  setScroll(document.scrollingElement, viewport.page);
}

// ---- Page wiring ----------------------------------------------------------------------------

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
