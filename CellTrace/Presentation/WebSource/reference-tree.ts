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
  // A link that does not say its file is named by its number, which has its brackets already.
  return `${x.alias != null ? x.alias + ' → ' : ''}${x.book.startsWith('[') ? x.book : '[' + x.book + ']'}${x.sheet}!${x.address}（外部ブック）`;
}
/** Where another workbook's cell is, for its tooltip: the name in full and the folder the link was saved with. */
function externalTitle(x: ExternalCellReferenceDto): string {
  const folder = book.externals.get(x.number)?.folder;
  return externalLabel(x) + (folder ? '\nフォルダー: ' + folder : '') + (x.value != null ? '\n保存値: ' + x.value : '');
}
/** The values kept for the sheet of another workbook; none when nothing was kept, and in a report. */
function externalSheet(x: ExternalCellReferenceDto): ExternalSheetDto | undefined {
  return book.externals.get(x.number)?.sheets.find(sheet => norm(sheet.name) === norm(x.sheet));
}

function traceMessage(text: string, tag: 'li' | 'div' = 'li') {
  const node = el(tag, text);
  node.className = 'trace-message';
  return node;
}

type SheetCells = Pick<SheetDto, 'cells'>;
const sortedValueCellCache = new WeakMap<SheetCells, (CellPosition & { item: CellDto })[]>();
/** The sheet's cells with values or formulas, sorted by row then column; built once per sheet. */
function sortedValueCells(sheet: SheetCells) {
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
function* rangeValueCells(sheet: SheetCells | undefined, ref: Bounds): Generator<CellDto, void, undefined> {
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
      const ifs = api.showIfs && item?.formula ? item.analysis?.ifs : undefined;
      setBranch(
        node,
        row,
        key,
        branchKey,
        ifs?.length
          ? () => ifReferenceList(ref.sheet, item!, refs, warnings, externals, branch, depth, branchKey)
          : () => referenceList(refs, warnings, externals, branch, depth, branchKey),
        isRoot || opensAt(depth),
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
  ) {
    const children = referenceRows(refs, path, depth, branchKey);
    appendExternals(children, externals, depth, branchKey);
    for (const warning of warnings) children.append(traceMessage(warning));
    if (!refs.length && !externals.length) children.append(traceMessage('特定できた参照元なし'));
    return children;
  }

  /** The references as rows one step deeper; many (a cell used by thousands of formulas) a page at a time. */
  function referenceRows(refs: readonly FormulaReferenceDto[], path: Set<string>, depth: number, branchKey: string) {
    const makeRow = ([i, child]: [number, FormulaReferenceDto]) =>
      makeReference(child, path, depth + 1, branchKey + '/r' + i);
    const children =
      refs.length > rangePageSize
        ? pagedList(refs.entries(), view.pages.get(branchKey) ?? 1, makeRow, () =>
            view.pages.set(branchKey, (view.pages.get(branchKey) ?? 1) + 1),
          )
        : el('ul');
    if (refs.length <= rangePageSize) refs.forEach((child, i) => children.append(makeRow([i, child])));
    return children;
  }

  /**
   * A formula with IFs: its references outside every IF, then each IF as a row with its condition and branch, and
   * under it the condition, the true and the false part with what each refers to and the IFs written in it. A
   * branch the saved values say was not taken is dimmed and left closed. IF and part rows are not steps of the
   * trace, so they do not count towards the depth.
   */
  function ifReferenceList(
    sheet: string,
    item: CellDto,
    refs: readonly FormulaReferenceDto[],
    warnings: readonly string[],
    externals: readonly ExternalCellReferenceDto[],
    path: Set<string>,
    depth: number,
    branchKey: string,
  ) {
    const analysis = item.analysis!;
    const ifs = analysis.ifs!;
    const formula = item.formula!;
    const shape = ifShape(ifs);
    const branches = ifBranchEstimates(item);
    // Cells found from the saved values (lookups, INDIRECT) are not placed in the IF; they stand with those outside.
    const written = new Set(analysis.refs.map(ifRefKey));
    const outside = [
      ...(analysis.refsOutsideIfs ?? []).flatMap(ifReference),
      ...refs.filter(ref => !written.has(ifRefKey(ref))),
    ];
    const children = referenceRows(outside, path, depth, branchKey);
    for (const index of shape.roots) children.append(makeIf(index));
    // One the analysis could not place in the formula stays here rather than go missing.
    const placed = new Set(ifExternals(analysis.operands, []).map(ifExternalKey));
    appendExternals(
      children,
      [
        ...ifExternals(
          analysis.operands,
          shape.roots.map(i => ifs[i]),
        ),
        ...externals.filter(external => !placed.has(ifExternalKey(external))),
      ],
      depth,
      branchKey,
    );
    for (const warning of warnings) if (warning !== ifAdvisory) children.append(traceMessage(warning));
    return children;

    function makeIf(index: number): HTMLLIElement {
      const it = ifs[index];
      const { node, row } = traceNode();
      node.className = 'trace-if';
      const ifKey = branchKey + '/if' + index;
      setBranch(
        node,
        row,
        'IF ' + (index + 1),
        ifKey,
        () => {
          const parts = el('ul');
          [it.condition, it.whenTrue, it.whenFalse].forEach((part, p) => parts.append(makePart(index, p, part)));
          return parts;
        },
        opensFreely(),
      );
      const condition = writtenFormula(formula, it.condition.operands, it.condition.start, it.condition.length);
      row.append(el('span', 'IF（' + shortText(condition) + '）'), valueText(ifBranchText(branches[index])));
      return node;
    }

    function makePart(index: number, p: number, part: DeepReadonly<WireIfPart>): HTMLLIElement {
      const taken = branches[index].taken;
      const unused = p > 0 && taken != null && taken !== (p === 1);
      const partKey = branchKey + '/if' + index + '/p' + p;
      const own = ifOwnReferences(part);
      const inner = shape.inside[index][p];
      const ownExternals = ifExternals(
        part.operands,
        inner.map(i => ifs[i]),
      );
      const { node, row } = traceNode();
      if (own.length || ownExternals.length || inner.length)
        setBranch(
          node,
          row,
          ifPartNames[p],
          partKey,
          () => {
            const list = referenceRows(own, path, depth, partKey);
            appendExternals(list, ownExternals, depth, partKey);
            for (const i of inner) list.append(makeIf(i));
            return list;
          },
          !unused && opensFreely(),
        );
      const text =
        p === 0
          ? ifConditionText(ifs[index], formula, sheet)
          : part.length
            ? writtenFormula(formula, part.operands, part.start, part.length)
            : p === 2
              ? 'FALSE（省略）'
              : '';
      row.append(el('span', ifPartNames[p]), valueText(shortText(text)));
      if (unused) {
        const badge = el('span', '使われない（推定）');
        badge.className = 'trace-badge';
        row.append(badge);
        row.setAttribute('data-branch', 'unused');
      }
      return node;
    }
  }

  /** Whether an IF or part row starts open: always, until the tree has its row limit. */
  function opensFreely() {
    if (rows < traceOpenRowLimit) return true;
    stopped = true;
    return false;
  }
  function valueText(text: string) {
    const value = el('span', text);
    value.className = 'trace-value';
    value.title = text;
    return value;
  }
  function shortText(text: string) {
    return text.length > 60 ? text.slice(0, 59) + '…' : text;
  }

  function makeReference(ref: FormulaReferenceDto, path: Set<string>, depth: number, branchKey: string) {
    if (ref.literal != null) return textRow(ref.alias + '（定数）', ref.literal);
    if (api.unavailableLabel && !api.sheet(ref.sheet))
      return textRow((ref.alias ? ref.alias + ' → ' : '') + cellName(ref.sheet, ref.addr), api.unavailableLabel);
    if (ref.r1 === ref.r2 && ref.c1 === ref.c2) {
      const addr = a1(ref.r1, ref.c1);
      return makeCell({ ...ref, addr }, api.lookup(ref.sheet, addr), path, depth, branchKey);
    }
    return makeRange(ref, path, depth, branchKey);
  }

  function makeRange(ref: SheetRange, path: Set<string>, depth: number, branchKey: string) {
    const { node, row } = traceNode();
    if (depth < traceDepthLimit)
      setBranch(
        node,
        row,
        cellName(ref.sheet, ref.addr),
        branchKey,
        () => rangeList(ref, path, depth, branchKey),
        opensAt(depth),
      );
    const summary = el('span', rangeSummary(ref));
    summary.className = 'trace-value';
    row.append(cellLabel(ref, false), summary);
    return node;
  }

  function appendExternals(
    list: HTMLUListElement,
    externals: readonly ExternalCellReferenceDto[],
    depth: number,
    branchKey: string,
  ) {
    externals.forEach((external, i) => list.append(makeExternal(external, depth + 1, branchKey + '/x' + i)));
  }

  /** Another workbook's cell with its kept value, or a range with the values kept for its cells under it. */
  function makeExternal(external: ExternalCellReferenceDto, depth: number, branchKey: string) {
    const { node, row } = traceNode();
    const isRange = external.r1 !== external.r2 || external.c1 !== external.c2;
    const sheet = isRange ? externalSheet(external) : undefined;
    const label = el('span', externalLabel(external));
    label.className = 'trace-external';
    label.title = externalTitle(external);
    const hasCells = !rangeValueCells(sheet, external).next().done;
    if (hasCells)
      setBranch(
        node,
        row,
        externalLabel(external),
        branchKey,
        () =>
          pagedList(
            rangeValueCells(sheet, external),
            view.pages.get(branchKey) ?? 1,
            item => textRow(item.address, api.display(item)),
            () => view.pages.set(branchKey, (view.pages.get(branchKey) ?? 1) + 1),
          ),
        opensAt(depth),
      );
    const text = !isRange
      ? (external.value ?? '保存値なし')
      : hasCells
        ? totalsSummary(rangeTotals(sheet!, external)) + (sheet!.cellsOmitted ? ' · 保存値が多いため一部のみ' : '')
        : book.reportMode
          ? '範囲（保存値は出力していません）'
          : sheet?.cellsOmitted
            ? '範囲（保存値が多いため省略）'
            : '範囲（保存値なし）';
    row.append(label, valueText(text));
    return node;
  }

  /** How many cells of the range hold something, and the total of their saved numbers. */
  function rangeSummary(ref: SheetRange) {
    const sheet = api.sheet(ref.sheet);
    return sheet ? totalsSummary(rangeTotals(sheet, ref)) : '範囲';
  }
  function totalsSummary(totals: RangeTotals) {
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
