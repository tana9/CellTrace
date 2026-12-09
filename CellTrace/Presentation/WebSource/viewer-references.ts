'use strict';
// The references panel: sources, the reference tree and the cells that depend on the current one.

// ---- References panel -----------------------------------------------------------------------

// Reverse references, bucketed by column so a lookup only checks ranges that can contain the cell.
interface DependentEntry {
  range: Bounds;
  owner: IndexedFormula;
}
interface DependentIndex {
  byColumn: Map<string, DependentEntry[]>;
  wide: Map<string, DependentEntry[]>;
}
const narrowRangeColumns = 64;
function dependentIndex(): DependentIndex {
  if (book.dependents) return book.dependents;
  const index: DependentIndex = { byColumn: new Map(), wide: new Map() };
  const add = (map: Map<string, DependentEntry[]>, key: string, entry: DependentEntry) => {
    const list = map.get(key);
    if (list) list.push(entry);
    else map.set(key, [entry]);
  };
  for (const owner of book.index.values())
    for (const ref of owner.refs) {
      if (ref.literal != null) continue;
      const entry = { range: ref, owner };
      if (ref.c2 - ref.c1 < narrowRangeColumns)
        for (let column = ref.c1; column <= ref.c2; column++) add(index.byColumn, ref.sheet + '\u0000' + column, entry);
      else add(index.wide, ref.sheet, entry);
    }
  return (book.dependents = index);
}
function findDependents(sheet: string, p: CellPosition): CellKey[] {
  const index = dependentIndex();
  const owners = new Set<IndexedFormula>();
  for (const list of [index.byColumn.get(sheet + '\u0000' + p.c), index.wide.get(sheet)])
    for (const { range, owner } of list ?? []) if (includes(range, p)) owners.add(owner);
  return [...owners].sort((a, b) => a.order - b.order);
}
/** The cells whose formulas refer to this one, cached for the selected cell (the tab count and the list share it). */
function impactResults(sheet: string, p: CellPosition): readonly CellKey[] {
  const key = id(sheet, p.addr);
  if (nav.impactCache?.key !== key) nav.impactCache = { key, results: findDependents(sheet, p) };
  return nav.impactCache.results;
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
    $('notice').textContent = '静的に特定できた参照を表示します。動的な参照先や実際に使われた分岐は確定しません。';
    return;
  }
  $('trace-tree').replaceChildren();
  if (nav.mode === 'impact') {
    renderImpactPage(impactResults(sheet, p));
    $('notice').textContent = '数式に書かれた直接の参照関係のみ。動的参照や条件分岐の実行結果は保証しません。';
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
  if (nav.mode !== 'impact' || !nav.impactCache || trigger.disabled) return;
  nav.impactPage += step;
  renderImpactPage(nav.impactCache.results);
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
