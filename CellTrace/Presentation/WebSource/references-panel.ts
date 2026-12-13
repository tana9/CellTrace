'use strict';
// The references panel: the selected cell's sources or dependents, as a tree that opens level by level.

// ---- References panel -----------------------------------------------------------------------

function impactMatch(sheet: string, p: CellPosition) {
  const key = cellId(sheet, p.addr);
  if (nav.impactCache?.key !== key) nav.impactCache = { key, owners: matchingOwners(sheet, p) };
  return nav.impactCache;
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
  renderTraceInputs(state(sheet, p.addr));
  renderTraceTree(sheet, p);
  // The tree's IF rows already show which branch went unused, so the note saying some might gives way to one on how
  // that was told.
  const notes = a.warnings.filter(warning => warning !== ifAdvisory);
  if (a.ifs?.length) notes.push(ifCaution);
  $('notice').textContent = nav.mode === 'impact' ? impactNotice() : notes.join(' ／ ');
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
  const dependents = nav.mode === 'impact';
  $('trace-panel').setAttribute('aria-label', dependents ? '影響先のツリー' : '参照元のツリー');
  $('trace-tree').replaceChildren(
    createReferenceTree(
      state(sheet, p.addr),
      {
        lookup: cell,
        refs: dependents ? dependentReferences : (s, a) => tracedFormula(s, a)?.refs,
        warnings: dependents ? () => [] : (s, a) => tracedFormula(s, a)?.warnings,
        showIfs: !dependents,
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
$('trace-expand').addEventListener('click', () => openTreeTo(Infinity));
$('trace-collapse').addEventListener('click', () => openTreeTo());
$('trace-copy').addEventListener('click', async () => {
  const text = referenceTreeText($('trace-tree'));
  if (!text) return;
  const lines = text.split('\n').length;
  reportStatus(
    (await copyText(text)) ? `参照ツリーを${lines}行コピーしました` : '参照ツリーをコピーできませんでした。',
  );
});
function hasBounds(ref: TraceTarget): ref is TraceTarget & Bounds {
  return ref.r1 !== undefined && ref.r2 !== undefined && ref.c1 !== undefined && ref.c2 !== undefined;
}
