// JSON sent by the desktop viewer and HTML report. Keep view-only refinements here.
type WireWorkbook = import('./generated/workbook-snapshot').WorkbookSnapshot;
type WireSheet = import('./generated/sheet-snapshot').SheetSnapshot;
type WireReview = import('./generated/formula-review-finding').FormulaReviewFinding;
type WireCell = import('./generated/cell-snapshot').CellSnapshot;
type WireAnnotation = import('./generated/cell-annotation').CellAnnotation;
type WireAnalysis = import('./generated/formula-analysis').FormulaAnalysis;
type WireOperand = import('./generated/formula-operand').FormulaOperand;
type WireReference = import('./generated/formula-reference').FormulaReference;
type WireIf = import('./generated/if-analysis').IfAnalysis;
type WireCellStyle = import('./generated/cell-style-snapshot').CellStyleSnapshot;
type WireCellBorder = import('./generated/cell-border-snapshot').CellBorderSnapshot;
type WireStyleRun = import('./generated/style-run-snapshot').StyleRunSnapshot;
type WireIfPart = import('./generated/if-part').IfPart;
type IfTestDto = DeepReadonly<import('./generated/if-test').IfTest>;
type LookupCallDto = DeepReadonly<import('./generated/lookup-call').LookupCall>;
type ExternalCellReferenceDto = DeepReadonly<import('./generated/external-cell-reference').ExternalCellReference>;
type ExternalBookDto = DeepReadonly<Omit<WireExternalBook, 'sheets'>> & {
  readonly sheets: readonly ExternalSheetDto[];
};
type WireExternalBook = import('./generated/external-book-snapshot').ExternalBookSnapshot;
type WireExternalSheet = import('./generated/external-sheet-snapshot').ExternalSheetSnapshot;
/** The values this workbook kept for the ranges its formulas refer to on one sheet of another workbook. */
interface ExternalSheetDto extends DeepReadonly<Omit<WireExternalSheet, 'cells'>> {
  readonly cells: readonly CellDto[];
}
type LookupArgumentDto = DeepReadonly<import('./generated/lookup-argument').LookupArgument>;
type WireTransferHeader = import('./generated/workbook-transfer-header').WorkbookTransferHeader;
type WireReport = import('./generated/interactive-report-payload').InteractiveReportPayload;
type ReportStartCell = import('./generated/report-start-cell').ReportStartCell;
type WireReviewResponse = import('./generated/formula-review-response').FormulaReviewResponse;

type DeepReadonly<T> = { readonly [K in keyof T]: DeepReadonly<T[K]> };

interface WorkbookDto extends DeepReadonly<Omit<WireWorkbook, 'sheets' | 'externalBooks'>> {
  readonly sheets: readonly SheetDto[];
  readonly externalBooks?: readonly ExternalBookDto[];
}
interface SheetDto extends DeepReadonly<Omit<WireSheet, 'cells' | 'reviewFindings'>> {
  readonly cells: readonly CellDto[];
  readonly reviewFindings?: readonly FormulaReviewDto[];
}
interface FormulaReviewDto extends Readonly<Omit<WireReview, 'kind'>> {
  readonly kind: `${WireReview['kind']}`;
}

// Preserve the viewer's narrower reference union and read-only collections.
interface CellDto extends Readonly<Omit<WireCell, 'valueType' | 'valueState' | 'analysis' | 'annotations'>> {
  readonly valueType: `${WireCell['valueType']}`;
  readonly valueState: `${WireCell['valueState']}`;
  readonly analysis?: FormulaAnalysisDto;
  readonly annotations?: readonly CellAnnotationDto[];
}
interface CellAnnotationDto extends Readonly<Omit<WireAnnotation, 'kind'>> {
  readonly kind: `${WireAnnotation['kind']}`;
}
interface WorkbookTransferHeader extends DeepReadonly<Omit<WireTransferHeader, 'workbook'>> {
  readonly workbook: WorkbookDto;
}
interface InteractiveReportPayload extends Readonly<Omit<WireReport, 'workbook'>> {
  readonly workbook: WorkbookDto;
}
interface FormulaReviewResponse extends Readonly<Omit<WireReviewResponse, 'findings'>> {
  readonly findings: readonly FormulaReviewDto[];
}

type Bounds = Pick<WireReference, 'r1' | 'r2' | 'c1' | 'c2'>;
interface CellPosition {
  r: number;
  c: number;
  addr: string;
}
interface CellKey {
  sheet: string;
  addr: string;
}
interface SheetRange extends Bounds, CellKey {
  alias?: WireReference['alias'] | null;
  literal?: null;
}
interface NamedConstant extends Required<Pick<WireReference, 'alias' | 'literal'>> {
  sheet?: null;
  addr?: null;
}
type FormulaReferenceDto = SheetRange | NamedConstant;
// The viewer also constructs empty analysis and refines the flat wire reference into a union.
interface FormulaAnalysisDto extends DeepReadonly<Omit<WireAnalysis, 'refs' | 'hasStaticSumRanges'>> {
  readonly refs: readonly FormulaReferenceDto[];
}
type FormulaOperandDto = DeepReadonly<WireOperand>;

interface ViewerSheet extends SheetDto {
  map: Map<string, CellDto>;
  merges: Bounds[];
  columnWidthRanges: readonly ColumnWidthRange[];
  rowHeightRanges: readonly RowHeightRange[];
  defaultColumnWidthPx: number;
  widths: Map<number, number>;
  reviewByAddress: Map<string, FormulaReviewDto>;
  /** The sheet's cell styles made readable, by the index each cell names. */
  looks: readonly CellLook[];
}
interface RowHeightRange {
  firstRow: number;
  lastRow: number;
  /** Pixels on the grid; 0 for hidden rows. */
  height: number;
}
interface ColumnWidthRange {
  firstColumn: number;
  lastColumn: number;
  width: number;
  isHidden: boolean;
}
/** Which way the reference tree follows the selected cell: to its sources, or to the formulas that use it. */
type ReferenceMode = 'src' | 'impact';
type TraceTarget = CellKey & Partial<Bounds> & { alias?: string | null };
type EmphasisRange = Bounds & { addr?: string };
interface ScrollPosition {
  top: number;
  left: number;
}
interface TraceView {
  branches: Map<string, boolean>;
  /** Cells and ranges fewer than this many steps from the root start open (Infinity: all), up to the row limit. Only the root when absent. */
  openDepth?: number;
  pages: Map<string, number>;
  scroll: ScrollPosition;
}
interface NavigationSnapshot {
  current: CellKey;
  origin: CellKey;
  mode: ReferenceMode;
  emphasis: EmphasisRange | null;
  traceView: TraceView;
  grid: ScrollPosition;
  page: ScrollPosition;
}
interface GoOptions {
  range?: EmphasisRange | null;
  setOrigin?: boolean;
  focusGrid?: boolean;
  record?: boolean;
  /** Scroll the cell into view without moving the focus, as the formula list below the sheet does. */
  reveal?: boolean;
}
interface TraceUi {
  lookup: (sheet: string, addr: string) => CellDto | undefined;
  /** A formula cell's references, when they differ from its analysis (INDIRECT targets added). */
  refs?: (sheet: string, addr: string) => readonly FormulaReferenceDto[] | undefined;
  /** A formula cell's notes, when they differ from its analysis (INDIRECT followed through saved values). */
  warnings?: (sheet: string, addr: string) => readonly string[] | undefined;
  display: (cell: CellDto | undefined) => string;
  sheet: (name: string) => SheetDto | undefined;
  open: (target: TraceTarget) => void;
  preview?: (button: HTMLButtonElement, target: TraceTarget) => void;
  unavailableLabel?: string;
  /** Show a formula's IFs as rows with their condition, branches and the branch taken (the sources tree). */
  showIfs?: boolean;
  /** What the root says when nothing branches from it; by default why a cell has no sources. */
  emptyRoot?: (cell: CellDto | undefined) => string;
}
