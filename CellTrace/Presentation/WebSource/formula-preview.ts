'use strict';

interface FormulaValuePart {
  text: string;
  sheet?: string | null;
  address?: string | null;
  /** A linked range such as A4:E7: following the link marks all of it. */
  range?: string | null;
  /** Another workbook's cell or range, which has no cell here to go to. */
  external?: ExternalCellReferenceDto;
}

/** Where the formula lives, so INDIRECT("B3") reads this sheet and a sheet name in its text can be checked. */
interface FormulaPreviewContext {
  sheet: string;
  sheetName: (name: string) => string | null;
}

function formulaValueParts(
  formula: string,
  operands: FormulaAnalysisDto['operands'],
  lookup: (sheet: string, address: string) => CellDto | undefined,
  context?: FormulaPreviewContext,
): FormulaValuePart[] {
  if (!operands?.length) return [{ text: formula }];
  const parts: FormulaValuePart[] = [];
  let cursor = 0;
  for (const operand of [...operands].sort((a, b) => a.start - b.start)) {
    const end = operand.start + operand.length;
    if (operand.start < cursor || operand.length <= 0 || end > formula.length) continue;
    const original = formula.slice(operand.start, end);
    const replacement = operand.external
      ? externalParts(original, operand, operand.external)
      : operand.indirect
        ? indirectParts(original, operand, lookup, context)
        : operandParts(original, operand, lookup);
    // Leave unresolved INDIRECT calls intact and still link any ordinary arguments inside.
    if (!replacement) continue;
    parts.push({ text: formula.slice(cursor, operand.start) }, ...replacement);
    cursor = end;
  }
  parts.push({ text: formula.slice(cursor) });
  return parts.filter(part => part.text);
}

/**
 * The formula as written, split so that each reference is its own part linked to its cell or range.
 * INDIRECT links to where it pointed when saved; one that cannot be followed stays text, its arguments linked.
 */
function formulaReferenceParts(
  formula: string,
  operands: FormulaAnalysisDto['operands'],
  lookup: (sheet: string, address: string) => CellDto | undefined,
  context?: FormulaPreviewContext,
): FormulaValuePart[] {
  const asWritten = operands?.map(operand => ({ ...operand, linkOnly: true }));
  return formulaValueParts(formula, asWritten, lookup, context);
}

/** Another workbook's cell: its kept value where it can be shown, otherwise the reference with the file's name. */
function externalParts(
  original: string,
  operand: FormulaOperandDto,
  external: ExternalCellReferenceDto,
): FormulaValuePart[] {
  const raw =
    operand.linkOnly || external.value == null || !external.valueType
      ? null
      : previewLiteral({ value: external.value, valueType: external.valueType }, operand.acceptsText === true);
  return raw === null ? [{ text: externalReferenceText(original, external), external }] : valueParts(raw, { external });
}
/** [1]Data!$B$3 as Excel shows it while the other workbook is closed, without the folder: [売上.xlsx]Data!$B$3. */
function externalReferenceText(original: string, external: ExternalCellReferenceDto): string {
  // A link that does not say its file is named by its number, as it is written.
  // A name of this workbook is left as it is.
  if (external.alias != null || external.book.startsWith('[')) return original;
  const name = '[' + external.book + ']' + external.sheet;
  const plain = /^[\p{L}\p{N}_.[\]]+$/u.test(name);
  return (plain ? name : "'" + name.replaceAll("'", "''") + "'") + original.slice(original.lastIndexOf('!'));
}
/** Part of a formula as written, with the files of other workbooks named in place of their numbers. */
function writtenFormula(
  formula: string,
  operands: FormulaAnalysisDto['operands'],
  start = 0,
  length = formula.length,
): string {
  const externals = (operands ?? [])
    .filter(o => o.external && o.start >= start && o.start + o.length <= start + length)
    .map(o => ({ ...o, start: o.start - start }));
  return formulaReferenceParts(formula.slice(start, start + length), externals, () => undefined)
    .map(part => part.text)
    .join('');
}

/** A cell, name or constant operand: its saved value where it can be shown, otherwise the text as written. */
function operandParts(
  original: string,
  operand: FormulaOperandDto,
  lookup: (sheet: string, address: string) => CellDto | undefined,
): FormulaValuePart[] {
  const source = operand.sheet && operand.address ? lookup(operand.sheet, operand.address) : null;
  // Every cell operand links to its cell, also when its value is not shown (blank, unsaved, text in SUM),
  // so the cause of an error or a missing result can be followed from here.
  const link = operand.sheet && operand.address ? { sheet: operand.sheet, address: operand.address } : {};
  if (operand.linkOnly) return [{ text: original, ...link, range: operand.range ?? null }];
  if (source?.valueState === 'missingCache') return [{ text: '〔未取得〕', ...link }];
  const raw =
    operand.literal != null ? numberLiteral(operand.literal) : previewLiteral(source, operand.acceptsText === true);
  return raw === null ? [{ text: original, ...link }] : valueParts(raw, link);
}

/** A value in place of its reference; a signed number goes in parentheses so "-5" reads right after an operator. */
function valueParts(raw: string, link: Pick<FormulaValuePart, 'sheet' | 'address' | 'external'>): FormulaValuePart[] {
  return /^[+-]/.test(raw) ? [{ text: '(' }, { text: raw, ...link }, { text: ')' }] : [{ text: raw, ...link }];
}

/**
 * INDIRECT(...) replaced by what it pointed at when the file was saved: the address is joined from its
 * text pieces and the saved values of its cells. One cell shows its value; a range shows the address.
 * Both link to the cell. An address that cannot be read stays as written.
 */
function indirectParts(
  original: string,
  operand: FormulaOperandDto,
  lookup: (sheet: string, address: string) => CellDto | undefined,
  context: FormulaPreviewContext | undefined,
): FormulaValuePart[] | null {
  const target = context ? indirectTarget(operand.indirect ?? [], lookup, context) : null;
  if (!target) return null;
  const link = { sheet: target.sheet, address: target.address };
  const written = target.sheet === context!.sheet ? target.range : excelReference(target.sheet, target.range);
  const range = target.range === target.address ? null : target.range;
  if (operand.linkOnly) return [{ text: original, ...link, range }];
  if (range) return [{ text: written, ...link, range }];
  const source = lookup(target.sheet, target.address);
  if (source?.valueState === 'missingCache') return [{ text: '〔未取得〕', ...link }];
  const raw = previewLiteral(source, operand.acceptsText === true);
  return raw === null ? [{ text: written, ...link }] : valueParts(raw, link);
}

function indirectTarget(
  pieces: NonNullable<FormulaOperandDto['indirect']>,
  lookup: (sheet: string, address: string) => CellDto | undefined,
  context: FormulaPreviewContext,
): { sheet: string; address: string; range: string } | null {
  const text = indirectText(pieces, lookup, context);
  return text === null ? null : parseIndirectAddress(text, context);
}

/** The address text INDIRECT received: its text pieces joined with the saved values of its cells. */
function indirectText(
  pieces: NonNullable<FormulaOperandDto['indirect']>,
  lookup: (sheet: string, address: string) => CellDto | undefined,
  context: FormulaPreviewContext,
): string | null {
  let text = '';
  for (const piece of pieces) {
    if (piece.text != null) {
      text += piece.text;
      continue;
    }
    if (!piece.sheet || !piece.address) return null;
    if (context.sheetName(piece.sheet) === null) return null;
    const source = lookup(piece.sheet, piece.address);
    // A blank cell joins as empty text; an unsaved or error value leaves the address unknown.
    if (source?.valueState === 'missingCache' || source?.valueType === 'Error') return null;
    if (!source || source.valueState === 'blank' || source.value == null) continue;
    text += source.valueType === 'Boolean' ? source.value.toUpperCase() : source.value;
  }
  return text;
}

/** An A1 address or range, optionally after a sheet name, on a sheet of this workbook. */
function parseIndirectAddress(
  text: string,
  context: FormulaPreviewContext,
): { sheet: string; address: string; range: string } | null {
  const match = /^(?:(?:'((?:[^']|'')+)'|([^!'"]+))!)?(\$?[A-Z]{1,3}\$?\d+)(?::(\$?[A-Z]{1,3}\$?\d+))?$/i.exec(
    text.trim(),
  );
  if (!match) return null;
  const sheet = context.sheetName(match[1]?.replaceAll("''", "'") ?? match[2] ?? context.sheet);
  const bounds = rect(match[4] ? match[3] + ':' + match[4] : match[3]!);
  return sheet && bounds ? { sheet, address: a1(bounds.r1, bounds.c1), range: bounds.addr } : null;
}

const indirectAlias = 'INDIRECT（保存値から）';

/**
 * Where the formula's INDIRECT calls pointed when the file was saved, as references for the source list,
 * the impact index and the tree. A target the formula already names directly is not repeated.
 */
function indirectReferences(
  analysis: FormulaAnalysisDto,
  lookup: (sheet: string, address: string) => CellDto | undefined,
  context: FormulaPreviewContext,
): SheetRange[] {
  const found: SheetRange[] = [];
  for (const operand of analysis.operands ?? []) {
    if (!operand.indirect) continue;
    const target = indirectTarget(operand.indirect, lookup, context);
    const bounds = target && rect(target.range);
    if (!target || !bounds) continue;
    const same = (r: FormulaReferenceDto) => r.sheet === target.sheet && r.addr === bounds.addr;
    if (analysis.refs.some(same) || found.some(same)) continue;
    found.push({ sheet: target.sheet, ...bounds, alias: indirectAlias });
  }
  return found;
}

/** The reason the analysis gives for INDIRECT, whose target is known only once the formula is calculated. */
const indirectUndetermined = 'INDIRECT: 動的に決まる参照は未確定';
/** The same reason once every INDIRECT of the formula was followed through the saved values. */
const indirectEstimated = 'INDIRECT: 保存値から参照先を推定（再計算で変わることがあります）';

/** Whether every INDIRECT of the formula leads somewhere through the saved values. */
function indirectAllFollowed(
  analysis: FormulaAnalysisDto,
  lookup: (sheet: string, address: string) => CellDto | undefined,
  context: FormulaPreviewContext,
): boolean {
  const calls = (analysis.operands ?? []).filter(operand => operand.indirect);
  return calls.length > 0 && calls.every(operand => indirectTarget(operand.indirect!, lookup, context) !== null);
}
/** The reasons, with INDIRECT's marked as estimated when its targets were followed through the saved values. */
function followedReasons<T extends readonly string[] | undefined>(reasons: T, followed: boolean): T {
  return (followed && reasons ? reasons.map(r => (r === indirectUndetermined ? indirectEstimated : r)) : reasons) as T;
}
/**
 * Why a reference cannot be followed: Excel features the viewer does not read (unsupported), references decided
 * only by calculating (undetermined), INDIRECT targets taken from the saved values (estimated), or cells of another
 * workbook, known by name and kept value but not opened (external).
 */
type TraceGapKind = 'unsupported' | 'undetermined' | 'estimated' | 'external';
/** The reason the analysis gives for another workbook's cells. */
const externalKept = '外部ブックの値は、このブックに保存されたものです（外部のファイルは開いていません）';
function traceGapKind(reason: string): TraceGapKind {
  if (reason === indirectEstimated) return 'estimated';
  if (reason === externalKept) return 'external';
  return reason.endsWith('未対応') || reason === '数式を解析できませんでした' ? 'unsupported' : 'undetermined';
}
/** Whether some reference of the formula is not known, beyond those estimated or named in another workbook. */
function hasUnknownReferences(reasons: readonly string[] | undefined): boolean {
  return (reasons ?? []).some(reason => ['unsupported', 'undetermined'].includes(traceGapKind(reason)));
}

const previewTextLength = 40;

function numberLiteral(text: string): string | null {
  return /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i.test(text) ? text : null;
}

/**
 * The saved value written as an Excel literal: numbers and errors anywhere, text ("済") and TRUE/FALSE only where the
 * analyzer marked the operand as compared, joined or chosen by IF. Long text is shortened for display.
 */
function previewLiteral(
  source: Pick<CellDto, 'value' | 'valueType'> | null | undefined,
  acceptsText: boolean,
): string | null {
  if (!source || source.value == null) return null;
  if (source.valueType === 'Number') return numberLiteral(source.value);
  // An error passes through any calculation, so it is shown wherever it is used: #DIV/0!, #N/A, ...
  if (source.valueType === 'Error') return /^#[A-Z0-9/!?_]+$/i.test(source.value) ? source.value : null;
  if (!acceptsText) return null;
  if (source.valueType === 'Boolean')
    return /^true$/i.test(source.value) ? 'TRUE' : /^false$/i.test(source.value) ? 'FALSE' : null;
  if (source.valueType !== 'Text') return null;
  const text = source.value.length > previewTextLength ? source.value.slice(0, previewTextLength) + '…' : source.value;
  return '"' + text.replaceAll('"', '""') + '"';
}
