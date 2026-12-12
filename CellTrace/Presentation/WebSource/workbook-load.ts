'use strict';
// Loading a workbook: preparing its sheets and formula index, and starting over at its first cell.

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
        rowHeightRanges: rowHeightRanges(s),
        widths: new Map<number, number>(),
        looks: (s.cellStyles ?? []).map(cellLook),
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
  for (const s of sheets)
    for (const c of s.cells) {
      if (!c.analysis) continue;
      const hasIndirect = c.analysis.operands?.some(o => o.indirect);
      const indirect = hasIndirect ? indirectReferences(c.analysis, cell, formulaContext(s.name)) : [];
      const refs = indirect.length ? [...c.analysis.refs, ...indirect] : c.analysis.refs;
      // An INDIRECT followed through the saved values is estimated, not unknown: its reason says so.
      const followed = !!hasIndirect && indirectAllFollowed(c.analysis, cell, formulaContext(s.name));
      index.set(cellId(s.name, c.address), {
        sheet: s.name,
        addr: c.address,
        ...c.analysis,
        refs,
        warnings: followedReasons(c.analysis.warnings, followed),
        unresolvedReferences: followedReasons(c.analysis.unresolvedReferences, followed),
        order: index.size,
      });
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
