'use strict';
// Loading a workbook, rendering the selected cell, checks and page wiring. Loaded after the other viewer-*.js files.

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
  book.sheets = prepareSheets(data.sheets, report?.includeReview === true);
  book.index = indexFormulas(data.sheets);
  book.dependents = null;
  selectStartCell(book.sheets.values().next().value!, previous);
  $('welcome').hidden = true;
  $('workspace').hidden = false;
  $('drop-cue-text').textContent = 'ここに Excel ブックをドロップして切り替え';
  if (review.ready) updateCheckStatus();
  grid = null;
  render();
  return true;
}
function resetSessionUi() {
  $('open-sum-check').hidden = book.reportMode;
  $('formula-result-sum').hidden = book.reportMode;
  $('formula-result-pattern').hidden = book.reportMode && !review.enabled;
  const reviewOption = $('review-enabled') as HTMLInputElement;
  if (reviewOption.parentElement) reviewOption.parentElement.hidden = book.reportMode;
  reviewOption.checked = false;
  $('check-status').textContent = '';
  $('check-menu').removeAttribute('open');
  sumChecks.clear();
  pinnedCells.clear();
  renderPinnedCells();
  formulaResults.reset();
  $('sum-check').removeAttribute('open');
  closeCellSearch();
}
function prepareSheets(sheets: readonly SheetDto[], includeReview: boolean): Map<string, ViewerSheet> {
  return new Map(
    sheets.map(s => [
      norm(s.name),
      {
        ...s,
        map: new Map(s.cells.map(c => [c.address, c])),
        merges: s.mergedRanges
          .map(r => rect(split(r)[1]))
          .filter((range): range is NonNullable<typeof range> => range !== null),
        widths: new Map<number, number>(),
        reviewByAddress: new Map<string, FormulaReviewDto>(
          (includeReview ? (s.reviewFindings ?? []) : []).map(finding => [finding.address, finding]),
        ),
      },
    ]),
  );
}
function indexFormulas(sheets: readonly SheetDto[]): Map<string, IndexedFormula> {
  const index = new Map<string, IndexedFormula>();
  for (const s of sheets)
    for (const c of s.cells)
      if (c.analysis)
        index.set(id(s.name, c.address), { sheet: s.name, addr: c.address, ...c.analysis, order: index.size });
  return index;
}
function selectStartCell(first: ViewerSheet, previous: CellKey | null) {
  const kept = previous && book.sheets.get(norm(previous.sheet));
  if (kept) {
    nav.current = nav.origin = state(kept.name, selectionAddress(previous.addr, kept.merges));
  } else {
    const firstAddress = first.cells.find(c => c.formula)?.address ?? first.cells[0]?.address ?? 'A1';
    nav.current = nav.origin = state(first.name, selectionAddress(firstAddress, first.merges));
  }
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

function render(focusGrid = false, viewport: NavigationSnapshot | null = null) {
  const { sheet, addr } = here();
  nav.lastAddress.set(sheet, addr);
  const point = pt(addr),
    sheetData = book.sheets.get(norm(sheet));
  if (!point || !sheetData) return;
  const relationship = active();
  renderSelection(sheet, addr, cell(sheet, addr), relationship.refs);
  renderReviewDetail(sheet, review.enabled ? sheetData.reviewByAddress.get(addr) : undefined, openReviewCell);
  const sumTarget = book.reportMode ? null : sumCheckTarget(cell(sheet, addr));
  ($('open-sum-check') as HTMLButtonElement).disabled = !sumTarget;
  renderSumCheck(
    here(),
    sumTarget,
    sumChecks,
    book.sheets,
    sheetKey,
    target => go(state(target.sheet, ab(target.c1) + target.r1), { focusGrid: true, range: target }),
    result => formulaResults.recordSum(here(), result),
  );
  const selection = drawCurrentGrid(sheetData, point, relationship);
  if (focusGrid && selection) {
    selection.focus({ preventScroll: true });
    if (!viewport) keepCellVisible($('sheet-scroll'), $('grid'), selection);
  }
  renderReferences(sheet, point, relationship);
  if (viewport) {
    setScroll($('sheet-scroll'), viewport.grid);
    setScroll(document.scrollingElement, viewport.page);
  }
}

function renderPinButton() {
  const pinButton = $('pin-current');
  const { sheet, addr } = here();
  const pinned = pinnedCells.has(id(sheet, addr));
  // An icon button: a filled pin when pinned. The label and tooltip carry the words.
  pinButton.setAttribute('aria-label', pinned ? 'ピン留めを解除' : 'ピン留め');
  pinButton.title = pinned ? 'このセルのピン留めを解除' : 'このセルをピン留め';
  pinButton.setAttribute('aria-pressed', String(pinned));
}
function renderPinnedCells() {
  $('pinned-panel').hidden = pinnedCells.size === 0;
  $('pinned-count').textContent = `ピン留めしたセル（${pinnedCells.size}件）`;
  $('pinned-list').replaceChildren(
    ...Array.from(pinnedCells, ([key, target]) => {
      const row = el('li');
      const jump = button(key, () => go(target, { focusGrid: true }));
      jump.className = 'pin-jump';
      jump.title = key;
      const remove = button('', () => {
        pinnedCells.delete(key);
        renderPinnedCells();
        renderPinButton();
        $('pin-current').focus({ preventScroll: true });
      });
      remove.className = 'icon-button unpin';
      remove.title = 'ピン留めを解除';
      remove.setAttribute('aria-label', `${key}のピン留めを解除`);
      row.append(jump, remove);
      return row;
    }),
  );
}
$('pin-current').addEventListener('click', () => {
  const current = here();
  const key = id(current.sheet, current.addr);
  if (!pinnedCells.delete(key)) pinnedCells.set(key, current);
  renderPinnedCells();
  renderPinButton();
});

const sourcePreview = new SourcePreview(cell, display);
function renderSelection(sheet: string, addr: string, c: CellDto | undefined, refs: readonly FormulaReferenceDto[]) {
  sourcePreview.clear();
  renderPinButton();
  $('sheet-title').textContent = sheet;
  $('summary').setAttribute('data-state', c?.valueState ?? 'blank');
  $('address').value = id(sheet, addr);
  $('address').removeAttribute('aria-invalid');
  $('selected').textContent = id(sheet, addr);
  $('value').textContent = display(c);
  $('formula').textContent = c?.formula ?? 'なし';
  renderCopyButtons(c);
  $('formula-preview-panel').hidden = !c?.formula;
  renderFormulaValueLinks(c);
  renderAnnotations(c?.annotations);
  $('vstatus').textContent =
    !c || c.valueState === 'blank'
      ? '空白セル'
      : c.valueState === 'cached'
        ? '保存済み計算結果（再計算未確認）'
        : c.valueState === 'missingCache'
          ? '計算結果が未保存または取得不可'
          : '入力値';
  const origin = nav.origin ?? here();
  $('back').disabled = !nav.back.length;
  $('forward').disabled = !nav.forward.length;
  $('origin').disabled = id(sheet, addr) === id(origin.sheet, origin.addr);
  $('sources').setAttribute('aria-pressed', String(nav.mode === 'src'));
  $('trace').setAttribute('aria-pressed', String(nav.mode === 'trace'));
  $('impact').setAttribute('aria-pressed', String(nav.mode === 'impact'));
  const linkedSheets = new Set(refs.filter(r => r.sheet && r.sheet !== sheet).map(r => r.sheet));
  $('tabs').replaceChildren(
    ...[...book.sheets.values()].map(x => {
      const b = button(x.name, () => openSheet(x));
      b.setAttribute('aria-current', String(x.name === sheet));
      markSheetButton(b, { name: x.name, hidden: x.isHidden === true, referenced: linkedSheets.has(x.name) });
      return b;
    }),
  );
}
function renderFormulaValueLinks(cellSnapshot: CellDto | undefined) {
  const parts = cellSnapshot?.formula
    ? formulaValueParts(cellSnapshot.formula, cellSnapshot.analysis?.operands, cell, {
        sheet: here().sheet,
        sheetName: name => book.sheets.get(norm(name))?.name ?? null,
      })
    : [];
  $('formula-preview').replaceChildren(
    ...parts.map(part => {
      if (!part.sheet || !part.address) return el('span', part.text);
      const name = id(part.sheet, part.address);
      const { sheet, address } = part;
      const range = part.range ? rect(part.range) : null;
      const link = button(part.text, () => go(state(sheet, address), { focusGrid: true, range }));
      link.className = 'formula-value-link';
      link.title = range ? id(sheet, range.addr) : name;
      link.setAttribute('aria-label', part.text + '：' + link.title + 'へ移動');
      sourcePreview.bind(link, { sheet, addr: address }, here().sheet);
      return link;
    }),
  );
}
function renderAnnotations(annotations: CellDto['annotations']) {
  $('annotations-panel').hidden = !annotations?.length;
  $('annotations-list').replaceChildren(
    ...(annotations ?? []).map(annotation => {
      const entry = el('article');
      entry.className = annotation.isReply ? 'annotation reply' : 'annotation';
      const type = annotation.kind === 'note' ? 'メモ' : annotation.isReply ? '返信' : 'コメント';
      const head = el('div', type + (annotation.author ? ' · ' + annotation.author : ''));
      head.className = 'annotation-label';
      const body = el('p', annotation.text);
      body.className = 'annotation-text';
      entry.append(head, body);
      return entry;
    }),
  );
}

// ---- Checks ---------------------------------------------------------------------------------

function openReviewCell(target: CellKey) {
  go(target, { focusGrid: true });
}
const formulaResults = new FormulaResultsPanel(target =>
  go(state(target.sheet, target.addr), { focusGrid: true, range: target.range }),
);
$('formula-results-open').addEventListener('click', () => {
  if (nav.current) formulaResults.open(book.sheets.values());
});
$('review-enabled').addEventListener('change', () =>
  setFormulaReview(($('review-enabled') as HTMLInputElement).checked),
);
$('open-sum-check').addEventListener('click', () => {
  if ($('sum-check').hidden) return;
  $('check-menu').removeAttribute('open');
  $('sum-check').setAttribute('open', '');
  $('sum-expected').focus();
});
function setFormulaReview(enabled: boolean): void {
  if (book.reportMode) return;
  review.enabled = enabled;
  if (enabled && !review.ready && !review.pending) {
    review.pending = true;
    const bridge =
      typeof window === 'undefined'
        ? undefined
        : (window as unknown as { chrome?: { webview?: ViewerBridge } }).chrome?.webview;
    if (bridge) bridge.postMessage('celltrace:formula-review');
    else {
      receiveFormulaReview(book.revision, null);
      return;
    }
  }
  updateCheckStatus();
  render();
}
function receiveFormulaReview(revision: number, response: FormulaReviewResponse[] | null): void {
  if (revision !== book.revision || !review.pending) return;
  review.pending = false;
  if (response === null) {
    review.enabled = false;
    formulaResults.updatePatterns(book.sheets.values(), false, false);
    ($('review-enabled') as HTMLInputElement).checked = false;
    $('check-status').textContent = 'チェックできませんでした。もう一度お試しください。';
  } else {
    for (const { name, findings } of response) {
      const marks = book.sheets.get(norm(name))?.reviewByAddress;
      for (const finding of findings) marks?.set(finding.address, finding);
    }
    review.ready = true;
    updateCheckStatus();
  }
  render();
}
function updateCheckStatus(): void {
  formulaResults.updatePatterns(book.sheets.values(), review.enabled, review.ready);
  const count = review.ready ? [...book.sheets.values()].reduce((n, s) => n + s.reviewByAddress.size, 0) : 0;
  $('check-status').textContent = !review.enabled
    ? ''
    : review.pending
      ? 'チェック中…'
      : count
        ? '要確認 ' + count + '件'
        : '数式のずれの候補はありません。';
}

// ---- Page wiring ----------------------------------------------------------------------------

installPanelSplitter($('workspace'), $('panel-splitter'), $('detail-panel'));
const sheetList = installSheetList(
  $('sheet-list-toggle') as HTMLButtonElement,
  $('sheet-list'),
  $('sheet-list-filter') as HTMLInputElement,
  $('sheet-list-items'),
  () => {
    const current = nav.current?.sheet;
    const referenced = new Set(
      active()
        .refs.filter(r => r.sheet && r.sheet !== current)
        .map(r => r.sheet),
    );
    return [...book.sheets.values()].map(sheet => ({
      name: sheet.name,
      current: sheet.name === current,
      referenced: referenced.has(sheet.name),
      hidden: sheet.isHidden === true,
    }));
  },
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
installCellCopy(
  () => (nav.current ? { ...nav.current, cell: cell(nav.current.sheet, nav.current.addr) } : null),
  message => ($('status').textContent = message),
);
if (typeof ResizeObserver !== 'undefined') {
  let pendingFrame = 0;
  const scheduleGridResize = () => {
    if (pendingFrame) return;
    pendingFrame = requestAnimationFrame(() => {
      pendingFrame = 0;
      resizeCurrentGrid();
    });
  };
  const gridObserver = new ResizeObserver(scheduleGridResize);
  gridObserver.observe($('sheet-scroll'));
  window.addEventListener('resize', scheduleGridResize);
}
$('jump').addEventListener('submit', e => {
  e.preventDefault();
  const query = $('address').value.trim();
  if (!query || !nav.current) return;
  const [sh, rest] = split(query.replace('！', '!'));
  const sheet = sh ? sheetKey(sh) : nav.current.sheet;
  const addr = pt(rest.trim().normalize('NFKC'));
  $('address').removeAttribute('aria-invalid');
  if (sheet && addr) {
    go(state(sheet, addr.addr), { setOrigin: true, focusGrid: true });
    return;
  }
  if (sh && addr) {
    closeCellSearch();
    $('address').setAttribute('aria-invalid', 'true');
    $('status').textContent = 'シートが見つかりません：' + sh;
    return;
  }
  const result = searchWorkbookCells(query, book.sheets.values(), nav.current.sheet, display);
  renderCellSearch(query, result, match => go(state(match.sheet, match.addr), { focusGrid: true }));
});
$('close-search').addEventListener('click', () => {
  closeCellSearch();
  $('address').focus();
});
$('address').addEventListener('input', () => {
  closeCellSearch();
  $('address').removeAttribute('aria-invalid');
});
$('address').addEventListener('keydown', e => {
  if (e.key === 'Escape' && !$('cell-search').hidden) {
    e.preventDefault();
    closeCellSearch();
  }
});
$('sources').addEventListener('click', () => setReferenceMode('src'));
$('trace').addEventListener('click', () => setReferenceMode('trace'));
$('impact').addEventListener('click', () => setReferenceMode('impact'));
$('origin').addEventListener('click', () => {
  if (nav.origin) go(nav.origin, { focusGrid: true });
});
$('back').addEventListener('click', () => navigateHistory(nav.back, nav.forward));
$('forward').addEventListener('click', () => navigateHistory(nav.forward, nav.back));
