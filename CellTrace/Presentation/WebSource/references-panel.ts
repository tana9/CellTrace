'use strict';
// The references panel: sources, the reference tree and the cells that depend on the current one.

// ---- References panel -----------------------------------------------------------------------

function impactMatch(sheet: string, p: CellPosition) {
  const key = cellId(sheet, p.addr);
  if (nav.impactCache?.key !== key) nav.impactCache = { key, owners: matchingOwners(sheet, p), results: null };
  return nav.impactCache;
}

/** Only the open impact panel needs a sorted list; the badge only needs the count. */
function impactResults(sheet: string, p: CellPosition): readonly CellKey[] {
  const match = impactMatch(sheet, p);
  return (match.results ??= [...match.owners].sort((a, b) => a.order - b.order));
}

let pendingImpactCount: { index: typeof book.index; key: CellId } | null = null;

function updateImpactCount(sheet: string, p: CellPosition) {
  const key = cellId(sheet, p.addr);
  if (
    nav.mode === 'impact' ||
    nav.impactCache?.key === key ||
    book.index.size < 5_000 ||
    typeof requestAnimationFrame !== 'function'
  ) {
    setTabCount('impact', '影響先', impactMatch(sheet, p).owners.length);
    return;
  }

  showImpactCountPending();
  if (pendingImpactCount?.index === book.index && pendingImpactCount.key === key) return;
  scheduleImpactCount(sheet, p, key);
}

function showImpactCountPending() {
  const badge = $('impact-count');
  badge.textContent = '…';
  badge.className = 'tab-count';
  $('impact').setAttribute('aria-label', '影響先（集計中）');
}

function scheduleImpactCount(sheet: string, p: CellPosition, key: CellId) {
  const request = { index: book.index, key };
  pendingImpactCount = request;
  // Let the workbook or newly selected cell paint before doing the count. A later selection or workbook wins.
  requestAnimationFrame(() =>
    setTimeout(() => {
      if (pendingImpactCount !== request) return;
      pendingImpactCount = null;
      const current = inspectedCell();
      if (book.index !== request.index || current?.sheet !== sheet || current.addr !== p.addr) return;
      setTabCount('impact', '影響先', impactMatch(sheet, p).owners.length);
      refreshGridHighlight();
    }, 0),
  );
}

/** A tab's count: shown even when 0 (dimmed), since knowing nothing refers here is useful too. */
function setTabCount(tab: string, label: string, count: number) {
  const badge = $(tab + '-count');
  badge.textContent = count.toLocaleString('ja-JP');
  badge.className = 'tab-count' + (count ? '' : ' zero');
  $(tab).setAttribute('aria-label', label + '（' + count.toLocaleString('ja-JP') + '件）');
}
function renderReferences(sheet: string, p: CellPosition, a: FormulaAnalysisDto) {
  const trace = nav.mode === 'trace';
  $('trace-panel').hidden = !trace;
  $('links-table').hidden = trace;
  if (nav.mode !== 'impact') $('impact-pager').hidden = true;
  renderTraceInputs(trace ? state(sheet, p.addr) : null);
  if (trace) renderTraceTree(sheet, p);
  else {
    $('trace-tree').replaceChildren();
    if (nav.mode === 'impact') renderImpactPage(impactResults(sheet, p));
    else
      renderReferenceRows(a.refs, noSourcesText(cell(sheet, p.addr), a.unresolvedReferences), sheet, a.externals ?? []);
  }
  const followsDependents = nav.mode === 'impact' || (trace && nav.traceView.dependents === true);
  $('notice').textContent = followsDependents ? impactNotice() : a.warnings.join(' ／ ');
}
/**
 * What an empty source list means: a value typed in has no sources, a formula may refer to nothing, or what it refers
 * to cannot be followed, for the reasons shown below the list.
 */
function noSourcesText(item: CellDto | undefined, reasons: readonly string[] | undefined): string {
  if (!item?.formula) return '入力値のため参照元なし';
  return hasUnknownReferences(reasons) ? '特定できた参照元なし（理由は下に表示）' : '参照を含まない数式';
}
/** The dependents' limits: formulas whose references are unknown, and INDIRECT targets taken from saved values. */
const traceGapCounts = new WeakMap<ReadonlyMap<CellId, IndexedFormula>, { unknown: number; estimated: number }>();
function workbookTraceGaps() {
  let counts = traceGapCounts.get(book.index);
  if (!counts) {
    counts = { unknown: 0, estimated: 0 };
    for (const formula of book.index.values()) {
      const reasons = formula.unresolvedReferences ?? [];
      if (hasUnknownReferences(reasons)) counts.unknown++;
      else if (reasons.length) counts.estimated++;
    }
    traceGapCounts.set(book.index, counts);
  }
  return counts;
}
function impactNotice(): string {
  const { unknown, estimated } = workbookTraceGaps();
  const notes: string[] = [];
  if (unknown)
    notes.push(
      '参照先を特定できない数式が' +
        unknown.toLocaleString('ja-JP') +
        '件あります。それらがこのセルを参照していても影響先には出ません',
    );
  if (estimated) notes.push('INDIRECTは保存値から推定した参照先で数えています');
  return notes.join(' ／ ');
}
/** The cells whose formulas refer to the cell, as references the tree can follow, in the workbook's order. */
function dependentReferences(sheet: string, addr: string): FormulaReferenceDto[] {
  const p = pt(addr);
  if (!p) return [];
  return [...matchingOwners(sheet, { ...p, addr })]
    .sort((a, b) => a.order - b.order)
    .flatMap(owner => {
      const bounds = rect(owner.addr);
      return bounds ? [{ sheet: owner.sheet, ...bounds }] : [];
    });
}
function renderTraceTree(sheet: string, p: CellPosition) {
  const dependents = nav.traceView.dependents === true;
  $('trace-sources').setAttribute('aria-pressed', String(!dependents));
  $('trace-dependents').setAttribute('aria-pressed', String(dependents));
  $('trace-tree').replaceChildren(
    createReferenceTree(
      state(sheet, p.addr),
      {
        lookup: cell,
        refs: dependents ? dependentReferences : (s, a) => tracedFormula(s, a)?.refs,
        warnings: dependents ? () => [] : (s, a) => tracedFormula(s, a)?.warnings,
        emptyRoot: dependents ? () => (workbookTraceGaps().unknown ? '特定できた影響先なし' : '影響先なし') : undefined,
        display,
        sheet: name => book.sheets.get(norm(name)),
        preview: (link, target) => sourcePreview.bind(link, target, sheet),
        unavailableLabel: book.reportMode ? '出力対象外' : undefined,
        open: ref =>
          go(state(ref.sheet, ref.c1 && ref.r1 ? a1(ref.r1, ref.c1) : ref.addr), {
            range: hasBounds(ref) ? ref : null,
            focusGrid: true,
          }),
      },
      nav.traceView,
    ),
  );
  setScroll($('trace-tree'), nav.traceView.scroll);
}
function renderReferenceRows(
  links: readonly FormulaReferenceDto[],
  emptyText: string,
  previewFrom?: string,
  externals: readonly ExternalCellReferenceDto[] = [],
) {
  const rows = [...links.map(r => referenceRow(r, previewFrom)), ...externals.map(externalRow)];
  $('links').replaceChildren(...(rows.length ? rows : [emptyReferenceRow(emptyText)]));
}
/** Another workbook's cell: shown as text with the value this workbook kept, since that file is not opened. */
function externalRow(x: ExternalCellReferenceDto): HTMLTableRowElement {
  const tr = el('tr');
  tr.append(el('td', externalLabel(x)), el('td', externalValue(x)));
  return tr;
}
// A reference and its value. A named constant shows its value; a sheet left out of a report cannot be opened.
function referenceRow(r: FormulaReferenceDto, previewFrom?: string): HTMLTableRowElement {
  const tr = el('tr'),
    td = el('td');
  if (r.literal != null) {
    td.textContent = r.alias + '（名前付き定数）';
    tr.append(td, el('td', r.literal));
    return tr;
  }
  const label = (r.alias ? r.alias + ' → ' : '') + cellName(r.sheet, r.addr);
  if (book.reportMode && !sheetKey(r.sheet)) {
    tr.append(el('td', label), el('td', '出力対象外'));
    return tr;
  }
  const link = button(label, () => go(state(r.sheet, a1(r.r1, r.c1)), { range: r, focusGrid: true }));
  if (previewFrom !== undefined) sourcePreview.bind(link, r, previewFrom);
  td.append(link);
  tr.append(td, el('td', r.r1 === r.r2 && r.c1 === r.c2 ? display(cell(r.sheet, a1(r.r1, r.c1))) : '範囲'));
  return tr;
}
function emptyReferenceRow(text: string): HTMLTableRowElement {
  const tr = el('tr'),
    td = el('td', text);
  td.colSpan = 2;
  tr.append(td);
  return tr;
}
function renderImpactPage(results: readonly CellKey[]) {
  const total = results.length;
  const lastPage = Math.max(0, Math.ceil(total / impactPageSize) - 1);
  nav.impactPage = Math.max(0, Math.min(nav.impactPage, lastPage));
  const start = nav.impactPage * impactPageSize,
    end = Math.min(total, start + impactPageSize);
  const range = results.slice(start, end).flatMap(x => {
    const bounds = rect(x.addr);
    return bounds ? [{ sheet: x.sheet, ...bounds }] : [];
  });
  renderReferenceRows(range, workbookTraceGaps().unknown ? '特定できた影響先なし' : '影響先なし');
  const number = (value: number) => value.toLocaleString('ja-JP');
  $('impact-pager').hidden = total === 0;
  $('impact-page-status').textContent = total ? `${number(start + 1)}〜${number(end)}件 / 全${number(total)}件` : '';
  $('impact-page-controls').hidden = lastPage === 0;
  ($('impact-prev') as HTMLButtonElement).disabled = nav.impactPage === 0;
  ($('impact-next') as HTMLButtonElement).disabled = nav.impactPage === lastPage;
}
function moveImpactPage(step: number, trigger: HTMLButtonElement) {
  const results = nav.impactCache?.results;
  if (nav.mode !== 'impact' || !results || trigger.disabled) return;
  nav.impactPage += step;
  renderImpactPage(results);
  if (trigger.disabled) $('impact-page-status').focus({ preventScroll: true });
}
$('trace-sources').addEventListener('click', () => setTraceDirection(false));
$('trace-copy').addEventListener('click', async () => {
  const text = referenceTreeText($('trace-tree'));
  if (!text) return;
  const lines = text.split('\n').length;
  reportStatus(
    (await copyText(text)) ? `参照ツリーを${lines}行コピーしました` : '参照ツリーをコピーできませんでした。',
  );
});
$('trace-dependents').addEventListener('click', () => setTraceDirection(true));
for (const [id, step] of [
  ['impact-prev', -1],
  ['impact-next', 1],
] as const) {
  const pageButton = $(id) as HTMLButtonElement;
  pageButton.addEventListener('click', () => moveImpactPage(step, pageButton));
}
function hasBounds(ref: TraceTarget): ref is TraceTarget & Bounds {
  return ref.r1 !== undefined && ref.r2 !== undefined && ref.c1 !== undefined && ref.c2 !== undefined;
}
