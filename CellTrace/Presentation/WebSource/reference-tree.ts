'use strict';

const rangePageSize = 25;
const traceDepthLimit = 32;
/** Opening every level stops once this many rows are shown, so a workbook whose cells share many paths does not freeze. */
const traceOpenRowLimit = 2000;

/**
 * A list that shows items a page at a time, with a button for the next page, starting with some pages shown. Says
 * so when there are no items.
 */
function pagedList<T>(
  items: Iterator<T, void>,
  pages: number,
  makeRow: (item: T) => HTMLLIElement,
  onNextPage: () => void,
): HTMLUListElement {
  const list = el('ul');
  let next = items.next();
  if (next.done) {
    list.append(traceMessage('この範囲に表示できる値・数式なし'));
    return list;
  }
  const loadRow = el('li');
  const load = () => {
    let firstNew: HTMLLIElement | null = null;
    for (let i = 0; i < rangePageSize && !next.done; i++) {
      const row = makeRow(next.value);
      firstNew ??= row;
      list.insertBefore(row, loadRow);
      next = items.next();
    }
    loadRow.hidden = next.done === true;
    return firstNew;
  };
  const more = button('次の' + rangePageSize + '件を表示', () => {
    onNextPage();
    const firstNew = load();
    if (loadRow.hidden) (firstNew?.children[0]?.children[0] as HTMLElement | undefined)?.focus();
  });
  loadRow.append(more);
  list.append(loadRow);
  for (let page = 0; page < pages && !next.done; page++) load();
  return list;
}

/**
 * The open part of a reference tree as indented text, one cell or range per line with its saved value, so a trace
 * can be pasted into a mail or a working paper. Closed branches and the "next page" buttons are left out.
 */
function referenceTreeText(tree: Element): string {
  const lines: string[] = [];
  const walk = (list: Element, depth: number) => {
    for (const item of Array.from(list.children) as HTMLElement[]) {
      if (item.hidden) continue;
      const indent = '  '.repeat(depth);
      if (item.className === 'trace-message') {
        lines.push(indent + '※ ' + item.textContent);
        continue;
      }
      const [row, ...rest] = Array.from(item.children) as HTMLElement[];
      if (row?.className !== 'trace-row') continue;
      const parts = (Array.from(row.children) as HTMLElement[]).filter(part => part.className !== 'trace-toggle');
      const badges = parts.filter(part => part.className === 'trace-badge').map(part => '［' + part.textContent + '］');
      const [label, value] = parts.filter(part => part.className !== 'trace-badge').map(part => part.textContent ?? '');
      lines.push(indent + label + (value ? '\t' + value : '') + (badges.length ? ' ' + badges.join(' ') : ''));
      for (const child of rest)
        if (child.tagName.toLowerCase() === 'ul' && !child.hidden) walk(child, depth + 1);
        else if (child.className === 'trace-message') lines.push(indent + '  ※ ' + child.textContent);
    }
  };
  for (const root of Array.from(tree.children)) walk(root, 0);
  return lines.join('\n');
}

/** [売上.xlsx]明細!B3（外部ブック）: how another workbook's cell is named in the source list and the tree. */
function externalLabel(x: ExternalCellReferenceDto): string {
  return `[${x.book}]${x.sheet}!${x.address}（外部ブック）`;
}
function externalValue(x: ExternalCellReferenceDto): string {
  return x.value ?? (x.address.includes(':') ? '範囲' : '保存値なし');
}

function traceMessage(text: string, tag: 'li' | 'div' = 'li') {
  const node = el(tag, text);
  node.className = 'trace-message';
  return node;
}

const sortedValueCellCache = new WeakMap<SheetDto, (CellPosition & { item: CellDto })[]>();
/** The sheet's cells with values or formulas, sorted by row then column; built once per sheet. */
function sortedValueCells(sheet: SheetDto) {
  let points = sortedValueCellCache.get(sheet);
  if (!points) {
    points = sheet.cells.flatMap(item => {
      const point = pt(item.address);
      return point && (item.value != null || item.formula) ? [{ item, ...point }] : [];
    });
    points.sort((a, b) => a.r - b.r || a.c - b.c);
    sortedValueCellCache.set(sheet, points);
  }
  return points;
}
/** The range's cells with values or formulas, row by row. */
function* rangeValueCells(sheet: SheetDto | undefined, ref: Bounds): Generator<CellDto, void, undefined> {
  if (!sheet) return;
  const points = sortedValueCells(sheet);
  let lo = 0,
    hi = points.length;
  while (lo < hi) {
    const mid = (lo + hi) >>> 1;
    if (points[mid].r < ref.r1) lo = mid + 1;
    else hi = mid;
  }
  for (let i = lo; i < points.length && points[i].r <= ref.r2; i++)
    if (points[i].c >= ref.c1 && points[i].c <= ref.c2) yield points[i].item;
}

function createReferenceTree(root: CellKey, api: TraceUi, view: TraceView): HTMLUListElement {
  const tree = el('ul');
  tree.className = 'trace-tree';
  const source = api.lookup(root.sheet, root.addr);
  let rows = 0;
  let stopped = false;
  tree.append(makeCell(root, source, new Set(), 0, 'root', true));
  if (stopped)
    tree.append(
      traceMessage(
        `開く行が${traceOpenRowLimit.toLocaleString('ja-JP')}行を超えたため、そこで止めました（残りは＋で開けます）`,
      ),
    );
  return tree;

  /** Whether a branch this deep starts open: within the depth asked for, until the tree has its row limit. */
  function opensAt(depth: number) {
    if (depth >= (view.openDepth ?? 0)) return false;
    if (rows < traceOpenRowLimit) return true;
    stopped = true;
    return false;
  }

  function makeCell(
    ref: TraceTarget,
    item: CellDto | undefined,
    path: Set<string>,
    depth: number,
    branchKey: string,
    isRoot = false,
    mark: BranchMark | null = null,
  ) {
    const { node, row } = traceNode();
    const key = cellId(ref.sheet, ref.addr);
    node.className = 'trace-node';
    const label = cellLabel(ref, isRoot);
    const value = el('span', api.display(item));
    value.className = 'trace-value';
    value.title = api.display(item);
    const refs = api.refs?.(ref.sheet, ref.addr) ?? item?.analysis?.refs ?? [];
    const warnings = api.warnings?.(ref.sheet, ref.addr) ?? item?.analysis?.warnings ?? [];
    const externals = item?.analysis?.externals ?? [];
    const cycle = path.has(key);
    if (!cycle && depth < traceDepthLimit && (refs.length || warnings.length || externals.length)) {
      const branch = new Set(path);
      branch.add(key);
      const marks = api.branchMarks?.(item) ?? null;
      setBranch(
        node,
        row,
        key,
        branchKey,
        () => referenceList(refs, warnings, externals, branch, depth, branchKey, marks),
        isRoot || (!mark?.unused && opensAt(depth)),
      );
    } else if (cycle || (depth >= traceDepthLimit && (refs.length || warnings.length))) {
      row.append(el('span', cycle ? '循環参照' : 'ここから先はセルを開いて表示'));
      row.children[0].className = 'trace-badge';
    } else if (isRoot) {
      node.append(
        traceMessage(api.emptyRoot?.(item) ?? (item?.formula ? '参照を含まない数式' : '入力値のため参照元なし'), 'div'),
      );
    }
    row.append(label, value);
    markBranch(row, mark);
    return node;
  }

  /** A cell's children: each reference, other workbooks' cells, then the warnings. */
  function referenceList(
    refs: readonly FormulaReferenceDto[],
    warnings: readonly string[],
    externals: readonly ExternalCellReferenceDto[],
    path: Set<string>,
    depth: number,
    branchKey: string,
    marks: ((ref: FormulaReferenceDto) => BranchMark | null) | null,
  ) {
    // Many references (a cell used by thousands of formulas) show a page at a time, as a range's cells do.
    const makeRow = ([i, child]: [number, FormulaReferenceDto]) =>
      makeReference(child, path, depth + 1, branchKey + '/r' + i, marks?.(child) ?? null);
    const children =
      refs.length > rangePageSize
        ? pagedList(refs.entries(), view.pages.get(branchKey) ?? 1, makeRow, () =>
            view.pages.set(branchKey, (view.pages.get(branchKey) ?? 1) + 1),
          )
        : el('ul');
    if (refs.length <= rangePageSize) refs.forEach((child, i) => children.append(makeRow([i, child])));
    for (const external of externals) children.append(textRow(externalLabel(external), externalValue(external)));
    for (const warning of warnings) children.append(traceMessage(warning));
    if (!refs.length && !externals.length) children.append(traceMessage('特定できた参照元なし'));
    return children;
  }

  function makeReference(
    ref: FormulaReferenceDto,
    path: Set<string>,
    depth: number,
    branchKey: string,
    mark: BranchMark | null,
  ) {
    if (ref.literal != null) return textRow(ref.alias + '（定数）', ref.literal);
    if (api.unavailableLabel && !api.sheet(ref.sheet))
      return textRow((ref.alias ? ref.alias + ' → ' : '') + cellName(ref.sheet, ref.addr), api.unavailableLabel);
    if (ref.r1 === ref.r2 && ref.c1 === ref.c2) {
      const addr = a1(ref.r1, ref.c1);
      return makeCell({ ...ref, addr }, api.lookup(ref.sheet, addr), path, depth, branchKey, false, mark);
    }
    return makeRange(ref, path, depth, branchKey, mark);
  }

  function makeRange(ref: SheetRange, path: Set<string>, depth: number, branchKey: string, mark: BranchMark | null) {
    const { node, row } = traceNode();
    if (depth < traceDepthLimit)
      setBranch(
        node,
        row,
        cellName(ref.sheet, ref.addr),
        branchKey,
        () => rangeList(ref, path, depth, branchKey),
        !mark?.unused && opensAt(depth),
      );
    const summary = el('span', rangeSummary(ref));
    summary.className = 'trace-value';
    row.append(cellLabel(ref, false), summary);
    markBranch(row, mark);
    return node;
  }

  /** How many cells of the range hold something, and the total of their saved numbers. */
  function rangeSummary(ref: SheetRange) {
    const sheet = api.sheet(ref.sheet);
    if (!sheet) return '範囲';
    const totals = rangeTotals(sheet, ref);
    const parts = ['範囲 ' + totals.count.toLocaleString('ja-JP') + '件'];
    if (totals.numbers) parts.push('合計 ' + totalFormat.format(totals.sum));
    if (totals.missing) parts.push('保存結果なし ' + totals.missing.toLocaleString('ja-JP') + '件');
    if (totals.errors) parts.push('エラー ' + totals.errors.toLocaleString('ja-JP') + '件');
    return parts.join(' · ');
  }

  /** A range's cells with values or formulas, shown a page at a time; the pages shown are remembered. */
  function rangeList(ref: SheetRange, path: Set<string>, depth: number, branchKey: string) {
    return pagedList(
      rangeValueCells(api.sheet(ref.sheet), ref),
      view.pages.get(branchKey) ?? 1,
      item =>
        makeCell({ sheet: ref.sheet, addr: item.address }, item, path, depth + 1, branchKey + '/c' + item.address),
      () => view.pages.set(branchKey, (view.pages.get(branchKey) ?? 1) + 1),
    );
  }
  function setBranch(
    node: HTMLLIElement,
    row: HTMLDivElement,
    name: string,
    branchKey: string,
    create: () => HTMLUListElement,
    expanded: boolean,
  ) {
    let list: HTMLUListElement | null = null;
    const toggle = button('＋', () => {
      view.branches.set(branchKey, !isOpen);
      setExpanded(!isOpen);
    });
    let isOpen = false;
    row.append(toggle);
    toggle.className = 'trace-toggle';
    function setExpanded(open: boolean) {
      isOpen = open;
      toggle.setAttribute('aria-expanded', String(open));
      toggle.setAttribute('aria-label', (open ? '折りたたむ：' : '参照を展開：') + name);
      toggle.textContent = open ? '−' : '＋';
      if (open && !list) {
        list = create();
        node.append(list);
      }
      if (list) list.hidden = !open;
    }
    setExpanded(view.branches.get(branchKey) ?? expanded);
  }

  /** The IF part a reference is in, and a dimmed row when the saved values say its branch was not used. */
  function markBranch(row: HTMLDivElement, mark: BranchMark | null) {
    if (!mark) return;
    for (const text of [mark.part, mark.unused ? '使われない分岐（推定）' : null]) {
      if (!text) continue;
      const badge = el('span', text);
      badge.className = 'trace-badge';
      row.append(badge);
    }
    if (mark.unused) row.setAttribute('data-branch', 'unused');
  }

  function cellLabel(ref: TraceTarget, isRoot: boolean) {
    const name = cellName(ref.sheet, ref.addr);
    const caption = (ref.alias ? ref.alias + ' → ' : '') + name;
    if (isRoot) return el('strong', caption);
    const b = button(caption, () => api.open(ref));
    b.className = 'trace-link';
    b.title = name;
    api.preview?.(b, ref);
    return b;
  }

  function traceNode() {
    const node = el('li'),
      row = el('div');
    row.className = 'trace-row';
    node.append(row);
    rows++;
    return { node, row };
  }

  /** A row that only shows text, such as a named constant or a sheet left out of the report. */
  function textRow(label: string, value: string) {
    const { node, row } = traceNode();
    row.append(el('span', label), el('span', value));
    return node;
  }
}
