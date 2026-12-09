'use strict';
// The references panel: sources, the reference tree and the cells that depend on the current one.

// ---- References panel -----------------------------------------------------------------------

// Store each distinct rectangle once, no matter how many columns it spans. The row tree puts a rectangle
// at the first midpoint it crosses, so a point query only visits one branch. Equal rectangles share owners.
interface DependentEntry {
  range: Bounds;
  owners: IndexedFormula[];
}
interface DependentRowNode {
  left?: DependentRowNode;
  right?: DependentRowNode;
  entries?: DependentEntry[];
}
type DependentIndex = Map<string, DependentRowNode>;
const lastExcelRow = 1_048_576;

function addDependent(node: DependentRowNode, entry: DependentEntry, low = 1, high = lastExcelRow): void {
  const middle = (low + high) >>> 1;
  if (entry.range.r2 < middle) addDependent((node.left ??= {}), entry, low, middle - 1);
  else if (entry.range.r1 > middle) addDependent((node.right ??= {}), entry, middle + 1, high);
  else (node.entries ??= []).push(entry);
}

function dependentIndex(): DependentIndex {
  if (book.dependents) return book.dependents;
  const sheets = new Map<string, Map<string, DependentEntry>>();
  for (const owner of book.index.values())
    for (const ref of owner.refs) {
      if (ref.literal != null || ref.r1 < 1 || ref.r2 > lastExcelRow || ref.r1 > ref.r2) continue;
      let entries = sheets.get(ref.sheet);
      if (!entries) sheets.set(ref.sheet, (entries = new Map()));
      const geometry = ref.r1 + ':' + ref.r2 + ':' + ref.c1 + ':' + ref.c2;
      const entry = entries.get(geometry);
      if (!entry) entries.set(geometry, { range: ref, owners: [owner] });
      else if (entry.owners.at(-1) !== owner) entry.owners.push(owner);
    }

  const index: DependentIndex = new Map();
  for (const [sheet, entries] of sheets) {
    const root: DependentRowNode = {};
    for (const entry of entries.values()) addDependent(root, entry);
    index.set(sheet, root);
  }
  return (book.dependents = index);
}

function matchingOwners(sheet: string, p: CellPosition): readonly IndexedFormula[] {
  let node = dependentIndex().get(sheet);
  let first: readonly IndexedFormula[] = [];
  let unique: Set<IndexedFormula> | undefined;
  for (let low = 1, high = lastExcelRow; node;) {
    const middle = (low + high) >>> 1;
    for (const { range, owners } of node.entries ?? []) {
      if (!includes(range, p)) continue;
      if (!first.length) first = owners;
      else {
        unique ??= new Set(first);
        for (const owner of owners) unique.add(owner);
      }
    }
    if (p.r === middle) break;
    if (p.r < middle) {
      high = middle - 1;
      node = node.left;
    } else {
      low = middle + 1;
      node = node.right;
    }
  }
  return unique ? [...unique] : first;
}

function impactMatch(sheet: string, p: CellPosition) {
  const key = id(sheet, p.addr);
  if (nav.impactCache?.key !== key) nav.impactCache = { key, owners: matchingOwners(sheet, p), results: null };
  return nav.impactCache;
}

/** Only the open impact panel needs a sorted list; the badge only needs the count. */
function impactResults(sheet: string, p: CellPosition): readonly CellKey[] {
  const match = impactMatch(sheet, p);
  return (match.results ??= [...match.owners].sort((a, b) => a.order - b.order));
}

let pendingImpactCount: { index: typeof book.index; key: string } | null = null;

function updateImpactCount(sheet: string, p: CellPosition) {
  const key = id(sheet, p.addr);
  if (
    nav.mode === 'impact' ||
    nav.impactCache?.key === key ||
    book.index.size < 5_000 ||
    typeof requestAnimationFrame !== 'function'
  ) {
    setTabCount('impact', '影響先', impactMatch(sheet, p).owners.length);
    return;
  }

  const badge = $('impact-count');
  badge.textContent = '…';
  badge.className = 'tab-count';
  $('impact').setAttribute('aria-label', '影響先（集計中）');
  if (pendingImpactCount?.index === book.index && pendingImpactCount.key === key) return;

  const request = { index: book.index, key };
  pendingImpactCount = request;
  // Let the workbook or newly selected cell paint before doing the count. A later selection or workbook wins.
  requestAnimationFrame(() =>
    setTimeout(() => {
      if (pendingImpactCount !== request) return;
      pendingImpactCount = null;
      if (book.index !== request.index || nav.current?.sheet !== sheet || nav.current.addr !== p.addr) return;
      setTabCount('impact', '影響先', impactMatch(sheet, p).owners.length);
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
  if (trace) {
    $('trace-tree').replaceChildren(
      createReferenceTree(
        here(),
        {
          lookup: cell,
          refs: (s, a) => book.index.get(id(s, a))?.refs,
          display,
          sheet: name => book.sheets.get(norm(name)),
          preview: (link, target) => sourcePreview.bind(link, target, sheet),
          unavailableLabel: book.reportMode ? '出力対象外' : undefined,
          open: ref =>
            go(state(ref.sheet, ref.c1 && ref.r1 ? ab(ref.c1) + ref.r1 : ref.addr), {
              range: hasBounds(ref) ? ref : null,
              focusGrid: true,
            }),
        },
        nav.traceView,
      ),
    );
    setScroll($('trace-tree'), nav.traceView.scroll);
    $('notice').textContent =
      '数式の参照と、保存値から特定できた参照を表示します。未確定の参照や実際に使われた分岐は保証しません。';
    return;
  }
  $('trace-tree').replaceChildren();
  if (nav.mode === 'impact') {
    renderImpactPage(impactResults(sheet, p));
    $('notice').textContent =
      '直接の影響先のみ。保存値から特定できた参照を含みます。未確定の参照や実際に使われた分岐は保証しません。';
  } else {
    renderReferenceRows(a.refs, a.warnings.length ? '確定できた参照元なし' : '検出した参照元なし', sheet);
    $('notice').textContent = a.warnings.join(' ／ ');
  }
}
function renderReferenceRows(links: readonly FormulaReferenceDto[], emptyText: string, previewFrom?: string) {
  $('links').replaceChildren(
    ...links.map(r => {
      const tr = el('tr'),
        td = el('td');
      if (r.literal != null) {
        td.textContent = r.alias + '（名前付き定数）';
        tr.append(td, el('td', r.literal));
        return tr;
      }
      const label = (r.alias ? r.alias + ' → ' : '') + id(r.sheet, r.addr);
      if (book.reportMode && !sheetKey(r.sheet)) {
        tr.append(el('td', label), el('td', '出力対象外'));
        return tr;
      }
      const link = button(label, () => go(state(r.sheet, ab(r.c1) + r.r1), { range: r, focusGrid: true }));
      if (previewFrom !== undefined) sourcePreview.bind(link, r, previewFrom);
      td.append(link);
      tr.append(td, el('td', r.r1 === r.r2 && r.c1 === r.c2 ? display(cell(r.sheet, ab(r.c1) + r.r1)) : '範囲'));
      return tr;
    }),
  );
  if (!links.length) {
    const tr = el('tr'),
      td = el('td', emptyText);
    td.colSpan = 2;
    tr.append(td);
    $('links').append(tr);
  }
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
  renderReferenceRows(range, '静的に特定できた影響先なし');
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
