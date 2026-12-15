'use strict';
// Viewer state shared by the viewer scripts: the open workbook, the review switch and the navigation position.

type IndexedFormula = CellKey & FormulaAnalysisDto & { order: number };
interface ViewerBridge {
  postMessage(message: ViewerCommand): void;
}

// The workbook on screen. loadWorkbook replaces all of it at once.
const book = {
  sheets: new Map<string, ViewerSheet>(),
  index: new Map<CellId, IndexedFormula>(),
  dependents: null as DependentIndex | null,
  /** The other workbooks the formulas refer to, by the number in [1]Sheet!A1. A report has only their names. */
  externals: new Map<number, ExternalBookDto>(),
  revision: 0,
  reportMode: false,
};
// The opt-in formula pattern review. In the app the scan runs in C#; a report embeds its results.
const review = { enabled: false, pending: false, ready: false, failed: false };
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
  impactCache: null as {
    key: CellId;
    owners: readonly IndexedFormula[];
    highlight?: DependentCells;
  } | null,
};
const pinnedCells = new Map<CellId, CellKey>();
const historyLimit = 60;
/** How many steps of the sources tree a report opened on a cell shows. "すべて展開" opens every step instead. */
const expandedTreeDepth = 3;

const sheetKey = (s: string) => findSheetName(s, book.sheets);
/** The formula's sheet, and the workbook's sheet names for the sheets its text names. */
function formulaContext(sheet: string): FormulaPreviewContext {
  return { sheet, sheetName: name => book.sheets.get(norm(name))?.name ?? null };
}
function cell(s: string, a: string) {
  return book.sheets.get(norm(s))?.map.get(a);
}
function here(): CellKey {
  if (!nav.current) throw Error('No workbook is loaded.');
  return nav.current;
}
function active(): FormulaAnalysisDto {
  const { sheet, addr } = here();
  return book.index.get(cellId(sheet, addr)) ?? { refs: [], warnings: [] };
}
function display(c: CellDto | undefined) {
  if (!c) return '空白';
  if (c.valueState === 'missingCache') return '未取得';
  return c.formattedValue ?? c.value ?? '空白';
}
/** The text a grid cell shows: nothing for a cell with no value, such as one with only a fill or a comment. */
function gridText(c: CellDto | undefined) {
  return !c || (c.valueState === 'blank' && c.formula == null) ? '' : display(c);
}
function state(sheet: string, addr: string): CellKey {
  return { sheet, addr };
}
function newTraceView(openDepth?: number): TraceView {
  return { branches: new Map(), openDepth, pages: new Map(), scroll: { top: 0, left: 0 } };
}
function saveTraceScroll() {
  nav.traceView.scroll = readScroll($('trace-tree'));
}
