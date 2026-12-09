'use strict';

const rangePageSize = 25;
const traceDepthLimit = 32;

function createReferenceTree(root: CellKey, api: TraceUi, view: TraceView): HTMLUListElement {
  const rowCache = new WeakMap<SheetDto, (CellPosition & { item: CellDto })[]>();
  const tree = el('ul');
  tree.className = 'trace-tree';
  const source = api.lookup(root.sheet, root.addr);
  tree.append(makeCell(root, source, new Set(), 0, 'root', true));
  return tree;

  function makeCell(
    ref: TraceTarget,
    item: CellDto | undefined,
    path: Set<string>,
    depth: number,
    branchKey: string,
    isRoot = false,
  ) {
    const node = el('li');
    const key = id(ref.sheet, ref.addr);
    node.className = 'trace-node';
    const row = el('div');
    row.className = 'trace-row';
    node.append(row);
    const label = cellLabel(ref, isRoot);
    const value = el('span', api.display(item));
    value.className = 'trace-value';
    value.title = api.display(item);
    const refs = api.refs?.(ref.sheet, ref.addr) ?? item?.analysis?.refs ?? [];
    const warnings = item?.analysis?.warnings ?? [];
    const cycle = path.has(key);
    if (!cycle && depth < traceDepthLimit && (refs.length || warnings.length)) {
      const branch = new Set(path);
      branch.add(key);
      setBranch(
        node,
        row,
        key,
        branchKey,
        () => {
          const children = el('ul');
          refs.forEach((child, i) => children.append(makeReference(child, branch, depth + 1, branchKey + '/r' + i)));
          for (const warning of warnings) children.append(message(warning));
          if (!refs.length) children.append(message('確定できた参照元なし'));
          return children;
        },
        isRoot,
      );
    } else if (cycle || (depth >= traceDepthLimit && (refs.length || warnings.length))) {
      row.append(el('span', cycle ? '循環参照' : 'ここから先はセルを開いて表示'));
      row.children[0].className = 'trace-badge';
    } else if (isRoot) {
      node.append(message('検出した参照元なし', 'div'));
    }
    row.append(label, value);
    return node;
  }

  function makeReference(ref: FormulaReferenceDto, path: Set<string>, depth: number, branchKey: string) {
    if (ref.literal != null) {
      const node = el('li');
      const row = el('div');
      row.className = 'trace-row';
      row.append(el('span', ref.alias + '（定数）'), el('span', ref.literal));
      node.append(row);
      return node;
    }
    if (api.unavailableLabel && !api.sheet(ref.sheet)) {
      const node = el('li'),
        row = el('div');
      row.className = 'trace-row';
      row.append(
        el('span', (ref.alias ? ref.alias + ' → ' : '') + id(ref.sheet, ref.addr)),
        el('span', api.unavailableLabel),
      );
      node.append(row);
      return node;
    }
    if (ref.r1 === ref.r2 && ref.c1 === ref.c2) {
      const addr = ab(ref.c1) + ref.r1;
      return makeCell({ ...ref, addr }, api.lookup(ref.sheet, addr), path, depth, branchKey);
    }
    const node = el('li'),
      row = el('div');
    row.className = 'trace-row';
    node.append(row);
    if (depth < traceDepthLimit)
      setBranch(
        node,
        row,
        id(ref.sheet, ref.addr),
        branchKey,
        () => {
          const list = el('ul');
          const items = rangeCells(ref);
          let next = items.next();
          const load = () => {
            let firstNew: HTMLLIElement | null = null;
            for (let i = 0; i < rangePageSize && !next.done; i++) {
              const item = next.value;
              const row = makeCell(
                { sheet: ref.sheet, addr: item.address },
                item,
                path,
                depth + 1,
                branchKey + '/c' + item.address,
              );
              firstNew ??= row;
              list.insertBefore(row, loadRow);
              next = items.next();
            }
            loadRow.hidden = next.done === true;
            return firstNew;
          };
          if (next.done) {
            list.append(message('この範囲に表示できる値・数式なし'));
            return list;
          }
          const loadRow = el('li');
          const more = button('次の' + rangePageSize + '件を表示', () => {
            view.pages.set(branchKey, (view.pages.get(branchKey) ?? 1) + 1);
            const firstNew = load();
            if (loadRow.hidden) (firstNew?.children[0]?.children[0] as HTMLElement | undefined)?.focus();
          });
          loadRow.append(more);
          list.append(loadRow);
          const pageCount = view.pages.get(branchKey) ?? 1;
          for (let page = 0; page < pageCount && !next.done; page++) load();
          return list;
        },
        false,
      );
    row.append(cellLabel(ref, false), el('span', '範囲'));
    return node;
  }

  function* rangeCells(ref: SheetRange): Generator<CellDto, void, undefined> {
    const sheet = api.sheet(ref.sheet);
    if (!sheet) return;
    if (!rowCache.has(sheet)) {
      const points = sheet.cells.flatMap(item => {
        const point = pt(item.address);
        return point && (item.value != null || item.formula) ? [{ item, ...point }] : [];
      });
      points.sort((a, b) => a.r - b.r || a.c - b.c);
      rowCache.set(sheet, points);
    }
    const points = rowCache.get(sheet) ?? [];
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
    const name = id(ref.sheet, ref.addr);
    const caption = (ref.alias ? ref.alias + ' → ' : '') + name;
    if (isRoot) return el('strong', caption);
    const b = button(caption, () => api.open(ref));
    b.className = 'trace-link';
    b.title = name;
    api.preview?.(b, ref);
    return b;
  }

  function message(text: string, tag: 'li' | 'div' = 'li') {
    const node = el(tag, text);
    node.className = 'trace-message';
    return node;
  }
}
