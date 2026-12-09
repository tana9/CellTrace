// JSON sent by WorkbookWebView using JsonSerializerDefaults.Web. Nulls can be omitted.
interface WorkbookDto {
  readonly fileName: string;
  readonly sheets: readonly SheetDto[];
  readonly names?: readonly { name: string; sheetScope?: string | null; refersTo: string }[];
}
interface SheetDto {
  readonly name: string;
  readonly isHidden?: boolean;
  readonly cells: readonly CellDto[];
  readonly mergedRanges: readonly string[];
  readonly tables?: readonly { name: string; columns: readonly { name: string; address?: string | null }[] }[] | null;
  readonly reviewFindings?: readonly FormulaReviewDto[] | null;
}
interface FormulaReviewDto {
  address: string;
  kind: 'formulaMismatch' | 'manualNumber';
  expectedFormula: string;
  above: string;
  below: string;
}
interface CellDto {
  readonly address: string;
  readonly formula?: string | null;
  readonly value?: string | null;
  readonly valueType: string;
  readonly valueState: 'input' | 'cached' | 'missingCache' | 'blank';
  readonly numberFormat?: string;
  readonly numberFormatId?: number;
  readonly formattedValue?: string | null;
  readonly analysis?: FormulaAnalysisDto | null;
  readonly annotations?: readonly CellAnnotationDto[] | null;
}
interface CellAnnotationDto {
  kind: 'note' | 'comment';
  author?: string | null;
  text: string;
  isReply?: boolean;
}
interface Bounds {
  r1: number;
  r2: number;
  c1: number;
  c2: number;
}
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
  alias?: string | null;
  literal?: null;
}
interface NamedConstant {
  alias: string;
  literal: string;
  sheet?: null;
  addr?: null;
}
type FormulaReferenceDto = SheetRange | NamedConstant;
interface FormulaAnalysisDto {
  readonly refs: readonly FormulaReferenceDto[];
  readonly warnings: readonly string[];
  readonly unresolvedReferences?: readonly string[] | null;
  readonly operands?: readonly FormulaOperandDto[] | null;
}
interface FormulaOperandDto {
  start: number;
  length: number;
  sheet?: string | null;
  address?: string | null;
  literal?: string | null;
  acceptsText?: boolean;
  linkOnly?: boolean;
  range?: string | null;
  indirect?: readonly { text?: string | null; sheet?: string | null; address?: string | null }[] | null;
}

interface ViewerSheet extends SheetDto {
  map: Map<string, CellDto>;
  merges: Bounds[];
  widths: Map<number, number>;
  reviewByAddress: Map<string, FormulaReviewDto>;
}
type ReferenceMode = 'src' | 'trace' | 'impact';
type TraceTarget = CellKey & Partial<Bounds> & { alias?: string | null };
type EmphasisRange = Bounds & { addr?: string };
interface ScrollPosition {
  top: number;
  left: number;
}
interface TraceView {
  branches: Map<string, boolean>;
  pages: Map<string, number>;
  scroll: ScrollPosition;
}
interface NavigationSnapshot {
  current: CellKey;
  origin: CellKey;
  mode: ReferenceMode;
  emphasis: EmphasisRange | null;
  traceView: TraceView;
  impactPage: number;
  grid: ScrollPosition;
  page: ScrollPosition;
}
interface GoOptions {
  range?: EmphasisRange | null;
  setOrigin?: boolean;
  focusGrid?: boolean;
  record?: boolean;
}
interface TraceUi {
  lookup: (sheet: string, addr: string) => CellDto | undefined;
  /** A formula cell's references, when they differ from its analysis (INDIRECT targets added). */
  refs?: (sheet: string, addr: string) => readonly FormulaReferenceDto[] | undefined;
  display: (cell: CellDto | undefined) => string;
  sheet: (name: string) => SheetDto | undefined;
  open: (target: TraceTarget) => void;
  preview?: (button: HTMLButtonElement, target: TraceTarget) => void;
  unavailableLabel?: string;
}
