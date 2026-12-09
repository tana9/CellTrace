'use strict';
interface ViewerElements {
  [id: string]: HTMLElement;
  address: HTMLInputElement;
  grid: HTMLTableElement;
  back: HTMLButtonElement;
  forward: HTMLButtonElement;
  origin: HTMLButtonElement;
}
function $<K extends string>(id: K): ViewerElements[K] {
  const node = document.getElementById(id);
  if (!node) throw Error('Missing viewer element: ' + id);
  return node as ViewerElements[K];
}
function el<K extends keyof HTMLElementTagNameMap>(tag: K, s?: string): HTMLElementTagNameMap[K] {
  const n = document.createElement(tag);
  if (s !== undefined) n.textContent = s;
  return n;
}
function button(s: string, f: () => void) {
  const b = el('button', s);
  b.type = 'button';
  b.addEventListener('click', f);
  return b;
}

type IndexedFormula = CellKey & FormulaAnalysisDto & { order: number };
interface FormulaReviewResponse {
  name: string;
  findings: FormulaReviewDto[];
}
interface ViewerBridge {
  postMessage(message: string): void;
}

// The workbook on screen. loadWorkbook replaces all of it at once.
const book = {
  sheets: new Map<string, ViewerSheet>(),
  index: new Map<string, IndexedFormula>(),
  dependents: null as DependentIndex | null,
  revision: 0,
  reportMode: false,
};
// The opt-in formula pattern review. In the app the scan runs in C#; a report embeds its results.
const review = { enabled: false, pending: false, ready: false };
// Where the user is and how they got there.
const nav = {
  current: null as CellKey | null,
  origin: null as CellKey | null,
  mode: 'src' as ReferenceMode,
  emphasis: null as EmphasisRange | null,
  traceView: newTraceView(),
  back: [] as NavigationSnapshot[],
  forward: [] as NavigationSnapshot[],
  lastAddress: new Map<string, string>(),
  impactPage: 0,
  impactCache: null as { key: string; results: CellKey[] } | null,
};
const sumChecks = new Map<string, string>();
const pinnedCells = new Map<string, CellKey>();
const historyLimit = 60;
const impactPageSize = 50;

const sheetKey = (s: string) => findSheetName(s, book.sheets);
function cell(s: string, a: string) {
  return book.sheets.get(norm(s))?.map.get(a);
}
function here(): CellKey {
  if (!nav.current) throw Error('No workbook is loaded.');
  return nav.current;
}
function active(): FormulaAnalysisDto {
  const { sheet, addr } = here();
  return book.index.get(id(sheet, addr)) ?? { refs: [], warnings: [] };
}
function display(c: CellDto | undefined) {
  if (!c) return '空白';
  if (c.valueState === 'missingCache') return '未取得';
  return c.formattedValue ?? c.value ?? '空白';
}
function state(sheet: string, addr: string): CellKey {
  return { sheet, addr };
}
function newTraceView(): TraceView {
  return { branches: new Map(), pages: new Map(), scroll: { top: 0, left: 0 } };
}
function readScroll(element: Element | null): ScrollPosition {
  return { top: element?.scrollTop ?? 0, left: element?.scrollLeft ?? 0 };
}
function setScroll(element: Element | null, pos: ScrollPosition) {
  if (element) {
    element.scrollTop = pos.top;
    element.scrollLeft = pos.left;
  }
}
function saveTraceScroll() {
  if (nav.mode === 'trace') nav.traceView.scroll = readScroll($('trace-tree'));
}

// ---- Navigation -----------------------------------------------------------------------------

function snapshot(): NavigationSnapshot {
  saveTraceScroll();
  return {
    current: here(),
    origin: nav.origin ?? here(),
    mode: nav.mode,
    emphasis: nav.emphasis,
    traceView: nav.traceView,
    impactPage: nav.impactPage,
    grid: readScroll($('sheet-scroll')),
    page: readScroll(document.scrollingElement),
  };
}
function pushHistory(stack: NavigationSnapshot[], entry: NavigationSnapshot) {
  stack.push(entry);
  if (stack.length > historyLimit) stack.shift();
}
function go(next: CellKey, { range = null, setOrigin = false, focusGrid = false, record = true }: GoOptions = {}) {
  const name = sheetKey(next.sheet);
  if (!name) return;
  const sheet = book.sheets.get(norm(name))!;
  next = state(name, selectionAddress(next.addr, sheet.merges));
  const from = here();
  const changed = id(next.sheet, next.addr) !== id(from.sheet, from.addr);
  const rangeChanged = (range?.addr ?? null) !== (nav.emphasis?.addr ?? null);
  const addHistory = record && (changed || rangeChanged);
  if (addHistory) pushHistory(nav.back, snapshot());
  else saveTraceScroll();
  // Grid clicks and arrow moves don't add entries, but can still fork the journey.
  if (changed || addHistory) nav.forward = [];
  if (setOrigin) nav.origin = next;
  if (changed) {
    nav.traceView = newTraceView();
    nav.impactPage = 0;
    nav.impactCache = null;
  }
  nav.current = next;
  nav.emphasis = range;
  closeCellSearch();
  render(focusGrid);
}
function navigateHistory(from: NavigationSnapshot[], to: NavigationSnapshot[]) {
  const target = from.pop();
  if (!target) return;
  pushHistory(to, snapshot());
  nav.current = target.current;
  nav.origin = target.origin;
  nav.mode = target.mode;
  nav.emphasis = target.emphasis;
  nav.traceView = target.traceView;
  nav.impactPage = target.impactPage;
  closeCellSearch();
  render(true, target);
}
function setReferenceMode(next: ReferenceMode) {
  if (nav.mode === next) return;
  saveTraceScroll();
  nav.mode = next;
  render();
}
function openSheet(sheet: SheetDto, focusGrid = false) {
  go(state(sheet.name, nav.lastAddress.get(sheet.name) ?? sheet.cells[0]?.address ?? 'A1'), { focusGrid });
}
function switchSheet(step: number) {
  if (!nav.current || ![-1, 1].includes(step)) return false;
  const ordered = [...book.sheets.values()];
  const position = ordered.findIndex(sheet => sheet.name === nav.current!.sheet) + step;
  const target = ordered[position];
  if (!target) return false;
  openSheet(target, true);
  return true;
}
document.addEventListener(
  'keydown',
  e => {
    if (!nav.current || !e.ctrlKey || e.altKey || e.metaKey || e.shiftKey || e.isComposing) return;
    if (e.key !== 'PageUp' && e.key !== 'PageDown') return;
    e.preventDefault();
    switchSheet(e.key === 'PageUp' ? -1 : 1);
  },
  true,
);

// ---- Loading a workbook ---------------------------------------------------------------------

function loadWorkbook(data: WorkbookDto, revision = 0, report?: { includeReview: boolean }) {
  if (!Array.isArray(data?.sheets) || data.sheets.length === 0) throw Error('表示できるワークシートがありません。');
  book.reportMode = report !== undefined;
  book.revision = revision;
  review.enabled = review.ready = report?.includeReview === true;
  review.pending = false;
  resetSessionUi();
  book.sheets = prepareSheets(data.sheets, report?.includeReview === true);
  book.index = indexFormulas(data.sheets);
  book.dependents = null;
  selectFirstCell(book.sheets.values().next().value!);
  $('welcome').hidden = true;
  $('workspace').hidden = false;
  $('drop-cue-text').textContent = 'ここに .xlsx をドロップして切り替え';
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
function selectFirstCell(first: ViewerSheet) {
  const firstAddress = first.cells.find(c => c.formula)?.address ?? first.cells[0]?.address ?? 'A1';
  nav.current = nav.origin = state(first.name, selectionAddress(firstAddress, first.merges));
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
  pinButton.textContent = pinned ? 'ピン留めを解除' : 'ピン留め';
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
      const remove = button('解除', () => {
        pinnedCells.delete(key);
        renderPinnedCells();
        renderPinButton();
        $('pin-current').focus({ preventScroll: true });
      });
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
      const b = button(x.name + (book.reportMode && x.isHidden ? '（非表示）' : ''), () => openSheet(x));
      b.setAttribute('aria-current', String(x.name === sheet));
      if (linkedSheets.has(x.name)) {
        b.className = 'has-reference';
        b.title = '選択セルがこのシートを参照しています。右の参照元から該当範囲へ移動できます。';
        b.setAttribute('aria-label', x.name + '（参照元あり）');
      }
      return b;
    }),
  );
}
function renderFormulaValueLinks(cellSnapshot: CellDto | undefined) {
  const parts = cellSnapshot?.formula
    ? formulaValueParts(cellSnapshot.formula, cellSnapshot.analysis?.operands, cell)
    : [];
  $('formula-preview').replaceChildren(
    ...parts.map(part => {
      if (!part.sheet || !part.address) return el('span', part.text);
      const name = id(part.sheet, part.address);
      const { sheet, address } = part;
      const link = button(part.text, () => go(state(sheet, address), { focusGrid: true }));
      link.className = 'formula-value-link';
      link.title = name;
      link.setAttribute('aria-label', part.text + '：' + name + 'へ移動');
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

// ---- Sheet grid -----------------------------------------------------------------------------

interface GridCell {
  button: HTMLButtonElement;
  r: number;
  c: number;
  label: string;
  merge?: Bounds;
  item?: CellDto;
  title: string;
}
interface GridView {
  sheet: ViewerSheet;
  r0: number;
  c0: number;
  rows: number;
  columns: number;
  cells: GridCell[];
  rowHeads: Map<number, HTMLElement>;
  columnHeads: Map<number, HTMLElement>;
}
let gridCapacity = { rows: 22, columns: 10 };
// The cells on screen. Moving inside the same window only redecorates them instead of rebuilding the table.
let grid: GridView | null = null;

function getGridCapacity() {
  const scroll = $('sheet-scroll');
  const height = typeof getComputedStyle === 'function' ? parseFloat(getComputedStyle(scroll).maxHeight) : NaN;
  // Keep the usual window at 22 × 10; show more cells when there is space without making the DOM unbounded.
  return {
    rows: Number.isFinite(height) ? Math.min(60, Math.max(22, Math.ceil((height - 28) / 28))) : 22,
    columns: Math.min(32, Math.max(10, Math.ceil((scroll.clientWidth - rowHeadingWidth) / defaultColumnWidth) || 10)),
  };
}
function gridWindow(p: CellPosition) {
  const { rows, columns } = gridCapacity;
  const r0 = p.r <= rows ? 1 : Math.min(1048577 - rows, p.r - 5);
  const c0 = p.c <= columns ? 1 : Math.min(16385 - columns, p.c - 3);
  return { r0, c0, rows, columns };
}
function drawCurrentGrid(sheet: ViewerSheet, point: CellPosition, relationship: FormulaAnalysisDto) {
  gridCapacity = getGridCapacity();
  const { sheet: name, addr } = here();
  const frame = gridWindow(point);
  if (
    !grid ||
    grid.sheet !== sheet ||
    grid.r0 !== frame.r0 ||
    grid.c0 !== frame.c0 ||
    grid.rows !== frame.rows ||
    grid.columns !== frame.columns
  )
    grid = buildGrid(sheet, frame);
  const rN = frame.r0 + frame.rows - 1,
    cN = frame.c0 + frame.columns - 1;
  $('status').textContent =
    name +
    ' ｜ 表示 ' +
    ab(frame.c0) +
    frame.r0 +
    '〜' +
    ab(cN) +
    rN +
    ' ｜ 矢印キーで移動・列見出しの境界をドラッグで調整';
  const refs = relationship.refs.filter((r): r is SheetRange => r.literal == null && r.sheet === name);
  return decorateGrid(grid, point, addr, refs);
}
function buildGrid(
  s: ViewerSheet,
  { r0, c0, rows, columns }: { r0: number; c0: number; rows: number; columns: number },
): GridView {
  const rN = r0 + rows - 1,
    cN = c0 + columns - 1;
  const table = $('grid'),
    scroll = $('sheet-scroll');
  // Look up merges once per window instead of scanning every merge for every cell.
  const mergeAt: (Bounds | undefined)[] = new Array(rows * columns);
  for (const m of s.merges) {
    if (m.r2 < r0 || m.r1 > rN || m.c2 < c0 || m.c1 > cN) continue;
    for (let r = Math.max(r0, m.r1); r <= Math.min(rN, m.r2); r++)
      for (let c = Math.max(c0, m.c1); c <= Math.min(cN, m.c2); c++) mergeAt[(r - r0) * columns + (c - c0)] = m;
  }
  const { columns: colgroup, head, columnHeads } = renderColumnHeaders(s.widths, c0, cN, table, scroll);
  const body = el('tbody');
  const cells: GridCell[] = [];
  const rowHeads = new Map<number, HTMLElement>();
  for (let i = r0; i <= rN; i++) {
    const tr = el('tr');
    const th = el('th', String(i));
    th.scope = 'row';
    rowHeads.set(i, th);
    tr.append(th);
    for (let j = c0; j <= cN; j++) {
      const m = mergeAt[(i - r0) * columns + (j - c0)];
      let ra = i,
        ca = j;
      if (m) {
        if (i !== Math.max(r0, m.r1) || j !== Math.max(c0, m.c1)) continue;
        ra = m.r1;
        ca = m.c1;
      }
      const label = ab(ca) + ra,
        item = cell(s.name, label),
        td = el('td');
      if (m) {
        td.colSpan = Math.min(cN, m.c2) - j + 1;
        td.rowSpan = Math.min(rN, m.r2) - i + 1;
        td.className = 'merged';
      } else if (item?.formula) td.className = 'sum';
      const b = button(item ? display(item) : '', () => go(state(s.name, label), { focusGrid: true, record: false }));
      cells.push({
        button: b,
        r: i,
        c: j,
        label,
        merge: m,
        item,
        title: id(s.name, label) + (item ? ': ' + display(item) : ''),
      });
      td.append(b);
      tr.append(td);
    }
    body.append(tr);
  }
  table.replaceChildren(colgroup, head, body);
  return { sheet: s, r0, c0, rows, columns, cells, rowHeads, columnHeads };
}
// Selection, highlight and review marks: everything that changes when the user moves within the window.
function decorateGrid(
  view: GridView,
  p: CellPosition,
  addr: string,
  refs: readonly Bounds[],
): HTMLButtonElement | null {
  let selection: HTMLButtonElement | null = null;
  for (const { button: b, r, c, label, merge, item, title } of view.cells) {
    const highlighted = isHighlightedCell(r, c, merge, refs, nav.emphasis);
    const selected = label === addr || Boolean(merge && includes(merge, p));
    let className =
      'cell' +
      (item?.valueType === 'Number' ? ' number' : '') +
      (selected ? ' selected' : '') +
      (highlighted ? ' ref' : '');
    let text = title;
    let labelled = false;
    if (item?.annotations?.length) {
      className += ' has-annotation';
      text += '（メモ・コメントあり）';
      labelled = true;
    }
    if (review.enabled && view.sheet.reviewByAddress.has(label)) {
      className += ' needs-review';
      text += '（数式の要確認候補）';
      labelled = true;
    }
    if (highlighted) {
      text += '（参照元または移動先の範囲）';
      labelled = true;
    }
    b.className = className;
    b.title = text;
    if (labelled) b.setAttribute('aria-label', text);
    else b.removeAttribute('aria-label');
    b.tabIndex = selected ? 0 : -1;
    b.setAttribute('aria-current', String(selected));
    if (selected) selection = b;
  }
  for (const [row, th] of view.rowHeads) th.className = row === p.r ? 'active-head' : '';
  for (const [column, th] of view.columnHeads) th.className = column === p.c ? 'active-head' : '';
  return selection;
}
function renderColumnHeaders(
  widths: Map<number, number>,
  first: number,
  last: number,
  table: HTMLTableElement,
  scroll: HTMLElement,
) {
  const columns = el('colgroup'),
    gutter = el('col');
  gutter.style.width = rowHeadingWidth + 'px';
  columns.append(gutter);
  const head = el('thead'),
    top = el('tr');
  const columnHeads = new Map<number, HTMLElement>();
  top.append(el('th', ''));
  const width = (column: number) => widths.get(column) ?? defaultColumnWidth;
  const updateGridWidth = () => {
    let total = rowHeadingWidth;
    for (let column = first; column <= last; column++) total += width(column);
    table.style.width = total + 'px';
  };
  for (let column = first; column <= last; column++) {
    const col = el('col'),
      th = el('th', ab(column)),
      handle = el('span');
    col.style.width = width(column) + 'px';
    columns.append(col);
    th.scope = 'col';
    columnHeads.set(column, th);
    handle.className = 'column-resizer';
    handle.title = ab(column) + '列の幅を調整（ダブルクリックでリセット）';
    handle.setAttribute('aria-hidden', 'true');
    attachColumnResizer(
      handle,
      () => width(column),
      pixels => {
        widths.set(column, pixels);
        col.style.width = pixels + 'px';
        updateGridWidth();
      },
      scroll,
    );
    th.append(handle);
    top.append(th);
  }
  head.append(top);
  updateGridWidth();
  return { columns, head, columnHeads };
}
function resizeCurrentGrid() {
  if (!nav.current) return;
  const capacity = getGridCapacity();
  if (capacity.rows === gridCapacity.rows && capacity.columns === gridCapacity.columns) return;
  const sheet = book.sheets.get(norm(nav.current.sheet)),
    point = pt(nav.current.addr);
  if (!sheet || !point) return;
  const table = $('grid'),
    scroll = $('sheet-scroll');
  const focused = table.contains(document.activeElement);
  const position = readScroll(scroll);
  const selection = drawCurrentGrid(sheet, point, active());
  setScroll(scroll, position);
  if (focused && selection) {
    selection.focus({ preventScroll: true });
    keepCellVisible(scroll, table, selection);
  }
}
$('grid').addEventListener('keydown', e => {
  const step = arrowSteps.get(e.key);
  if (
    !step ||
    !(e.target instanceof HTMLElement) ||
    !e.target.classList.contains('cell') ||
    e.altKey ||
    e.ctrlKey ||
    e.metaKey ||
    e.shiftKey
  )
    return;
  e.preventDefault();
  const { sheet: name, addr } = here();
  const sheet = book.sheets.get(norm(name));
  const point = pt(addr);
  if (!point || !sheet) return;
  const address = nextGridAddress(point, step, sheet.merges);
  if (address) go(state(name, address), { focusGrid: true, record: false });
});
function isHighlightedCell(
  r: number,
  c: number,
  merge: Bounds | undefined,
  refs: readonly Bounds[],
  jumpedRange: Bounds | null,
) {
  const bounds = merge ?? { r1: r, r2: r, c1: c, c2: c };
  const intersects = (range: Bounds) =>
    range.r1 <= bounds.r2 && range.r2 >= bounds.r1 && range.c1 <= bounds.c2 && range.c2 >= bounds.c1;
  return Boolean(jumpedRange && intersects(jumpedRange)) || refs.some(intersects);
}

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
    const key = id(sheet, p.addr);
    if (nav.impactCache?.key !== key) nav.impactCache = { key, results: findDependents(sheet, p) };
    renderImpactPage(nav.impactCache.results);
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
