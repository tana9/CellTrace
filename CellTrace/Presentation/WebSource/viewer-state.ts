'use strict';
// Viewer state shared by the viewer scripts: the open workbook, the review switch and the navigation position.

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
  impactCache: null as { key: string; owners: readonly IndexedFormula[]; results: IndexedFormula[] | null } | null,
};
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
