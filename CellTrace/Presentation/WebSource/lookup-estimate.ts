'use strict';
// Which row or cell a lookup function used, worked out from the saved values. Nothing is recalculated, so an
// estimate can differ from what Excel finds after recalculating; every note says so.

type LookupValue =
  { kind: 'number'; number: number } | { kind: 'text'; text: string } | { kind: 'boolean'; boolean: boolean };

/** What one call used: the cell it returned or matched, the value it gives, and a note for the reader. */
interface LookupEstimate {
  target: SheetRange | null;
  value: LookupValue | null;
  note: string | null;
}
const noEstimate: LookupEstimate = { target: null, value: null, note: null };
const estimatedFromSaved = '保存値から推定';

// ---- Values ---------------------------------------------------------------------------------------

function finiteValue(number: number): LookupValue | null {
  return Number.isFinite(number) ? { kind: 'number', number } : null;
}
/** A date as Excel's serial number. Saved dates arrive as "MM/dd/yyyy HH:mm:ss". */
function dateSerial(text: string): number {
  const m = /^(\d{1,2})\/(\d{1,2})\/(\d{4}) (\d{1,2}):(\d{2}):(\d{2})$/.exec(text);
  if (!m) return NaN;
  const [, month, day, year, hour, minute, second] = m.map(Number);
  return Date.UTC(year, month - 1, day, hour, minute, second) / 86_400_000 + 25_569;
}
/** A duration as a fraction of a day. Saved durations arrive as "[-][d.]hh:mm:ss[.fff]". */
function durationDays(text: string): number {
  const m = /^(-)?(?:(\d+)\.)?(\d{1,2}):(\d{2}):(\d{2}(?:\.\d+)?)$/.exec(text);
  if (!m) return NaN;
  const days = Number(m[2] ?? 0) + (Number(m[3]) * 3600 + Number(m[4]) * 60 + Number(m[5])) / 86_400;
  return m[1] ? -days : days;
}
function savedLookupValue(item: CellDto | undefined): LookupValue | null {
  if (!item || item.value == null) return null;
  switch (item.valueType) {
    case 'Number':
      return finiteValue(Number(item.value));
    case 'Text':
      return { kind: 'text', text: item.value };
    case 'Boolean':
      return { kind: 'boolean', boolean: /^true$/i.test(item.value) };
    case 'DateTime':
      return finiteValue(dateSerial(item.value));
    case 'TimeSpan':
      return finiteValue(durationDays(item.value));
    default:
      return null;
  }
}
/** A constant as the analysis writes it: text after a leading double quote, TRUE/FALSE, or a number. */
function literalLookupValue(text: string): LookupValue | null {
  if (text.startsWith('"')) return { kind: 'text', text: text.slice(1) };
  if (text === 'TRUE' || text === 'FALSE') return { kind: 'boolean', boolean: text === 'TRUE' };
  return text.trim() ? finiteValue(Number(text)) : null;
}
function shownLookupValue(value: LookupValue): string {
  if (value.kind === 'text') return '「' + value.text + '」';
  if (value.kind === 'boolean') return value.boolean ? 'TRUE' : 'FALSE';
  return value.number.toLocaleString('ja-JP', { maximumFractionDigits: 10 });
}
/** -1, 0 or 1 when the values can be put in order; null when they are of different kinds. */
function compareLookupValues(a: LookupValue, b: LookupValue): number | null {
  if (a.kind !== b.kind) return null;
  if (a.kind === 'number') {
    const y = (b as typeof a).number;
    return Math.abs(a.number - y) <= Math.abs(y) * 1e-14 ? 0 : a.number < y ? -1 : 1;
  }
  if (a.kind === 'boolean') return Number(a.boolean) - Number((b as typeof a).boolean);
  const x = a.text.toUpperCase(),
    y = (b as typeof a).text.toUpperCase();
  return x === y ? 0 : x < y ? -1 : 1;
}
/** Excel's wildcards: * any text, ? one character, ~ before either for the character itself. */
function wildcardPattern(text: string): RegExp | null {
  if (!/[*?~]/.test(text)) return null;
  let source = '';
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (ch === '~' && i + 1 < text.length) source += text[++i].replace(/[\\^$.*+?()[\]{}|]/g, '\\$&');
    else if (ch === '*') source += '[\\s\\S]*';
    else if (ch === '?') source += '[\\s\\S]';
    else source += ch.replace(/[\\^$.*+?()[\]{}|/]/g, '\\$&');
  }
  return new RegExp('^' + source + '$', 'i');
}

// ---- Arguments -------------------------------------------------------------------------------------

function argumentValue(arg: LookupArgumentDto | undefined): LookupValue | null {
  if (!arg) return null;
  if (arg.literal != null) return literalLookupValue(arg.literal);
  const r = arg.reference;
  if (r?.sheet) return r.r1 === r.r2 && r.c1 === r.c2 ? savedLookupValue(cell(r.sheet, a1(r.r1, r.c1))) : null;
  return arg.call ? estimateLookup(arg.call).value : null;
}
function argumentNumber(arg: LookupArgumentDto | undefined, fallback: number): number | null {
  if (!arg) return fallback;
  const value = argumentValue(arg);
  if (value?.kind === 'boolean') return Number(value.boolean);
  return value?.kind === 'number' ? Math.trunc(value.number) : null;
}
function argumentRange(arg: LookupArgumentDto | undefined): SheetRange | null {
  const r = arg?.reference;
  return r?.sheet && r.addr && r.r1 && r.c1
    ? { sheet: r.sheet, addr: r.addr, r1: r.r1, r2: r.r2, c1: r.c1, c2: r.c2 }
    : null;
}
function sheetRange(sheet: string, r1: number, c1: number, r2 = r1, c2 = c1): SheetRange {
  const addr = r1 === r2 && c1 === c2 ? a1(r1, c1) : a1(r1, c1) + ':' + a1(r2, c2);
  return { sheet, addr, r1, r2, c1, c2 };
}

// ---- Matching ---------------------------------------------------------------------------------------

/**
 * exact: equal; wildcard: equal, with * ? ~ in text; smaller/larger: equal, else the nearest on that side in any
 * order (XLOOKUP -1/1); ascending/descending: Excel's approximate match on sorted values (VLOOKUP TRUE, MATCH 1/-1).
 */
type LookupMatch = 'exact' | 'wildcard' | 'smaller' | 'larger' | 'ascending' | 'descending';

/** Where the key is along a row or column, counted from 0; -1 when it is not there. */
function findPosition(vector: SheetRange, key: LookupValue, match: LookupMatch, reverse = false): number {
  const vertical = vector.c1 === vector.c2;
  const entries: { index: number; value: LookupValue }[] = [];
  for (const item of rangeValueCells(book.sheets.get(norm(vector.sheet)), vector)) {
    const value = savedLookupValue(item),
      p = pt(item.address);
    if (value && p) entries.push({ index: vertical ? p.r - vector.r1 : p.c - vector.c1, value });
  }
  if (reverse) entries.reverse();
  const pattern = match === 'wildcard' && key.kind === 'text' ? wildcardPattern(key.text) : null;
  let found = -1,
    best: LookupValue | null = null;
  for (const { index, value } of entries) {
    if (pattern) {
      if (value.kind === 'text' && pattern.test(value.text)) return index;
      continue;
    }
    const order = compareLookupValues(value, key);
    if (order === null) continue;
    if (match === 'exact' || match === 'wildcard') {
      if (order === 0) return index;
    } else if (match === 'ascending' || match === 'descending') {
      // Sorted values: keep the last one on the key's side, stop at the first past it.
      if (match === 'ascending' ? order > 0 : order < 0) break;
      found = index;
    } else {
      if (order === 0) return index;
      const side = match === 'smaller' ? order < 0 : order > 0;
      const nearer =
        best === null ||
        (match === 'smaller' ? compareLookupValues(value, best)! > 0 : compareLookupValues(value, best)! < 0);
      if (side && nearer) {
        best = value;
        found = index;
      }
    }
  }
  return found;
}
/** One row or column of a range: the row (vertical) or column at the position, across the range. */
function slice(range: SheetRange, vertical: boolean, position: number): SheetRange | null {
  if (vertical) {
    const r = range.r1 + position;
    return r <= range.r2 ? sheetRange(range.sheet, r, range.c1, r, range.c2) : null;
  }
  const c = range.c1 + position;
  return c <= range.c2 ? sheetRange(range.sheet, range.r1, c, range.r2, c) : null;
}
function valueAt(range: SheetRange | null): LookupValue | null {
  return range && range.r1 === range.r2 && range.c1 === range.c2
    ? (savedLookupValue(cell(range.sheet, range.addr)) ?? { kind: 'number', number: 0 })
    : null;
}
function notFound(fn: string, key: LookupValue, where: SheetRange): LookupEstimate {
  return {
    target: null,
    value: null,
    note: `${fn}: 検索値 ${shownLookupValue(key)} は ${cellName(where.sheet, where.addr)} に見つかりません（${estimatedFromSaved}）`,
  };
}

// ---- Functions ------------------------------------------------------------------------------------

/** VLOOKUP and HLOOKUP: the key in the table's first column (row), then the cell that many columns (rows) along. */
function tableLookup(call: LookupCallDto, vertical: boolean): LookupEstimate {
  const [keyArg, tableArg, indexArg, modeArg] = call.arguments;
  const key = argumentValue(keyArg),
    table = argumentRange(tableArg),
    index = argumentNumber(indexArg, NaN),
    approximate = argumentNumber(modeArg, 1);
  if (!key || !table || !index || index < 1 || approximate === null) return noEstimate;
  const keys = vertical
    ? sheetRange(table.sheet, table.r1, table.c1, table.r2, table.c1)
    : sheetRange(table.sheet, table.r1, table.c1, table.r1, table.c2);
  const position = findPosition(keys, key, approximate ? 'ascending' : 'wildcard');
  if (position < 0) return notFound(call.function, key, keys);
  const r = vertical ? table.r1 + position : table.r1 + index - 1,
    c = vertical ? table.c1 + index - 1 : table.c1 + position;
  if (r > table.r2 || c > table.c2) return noEstimate;
  const matched = vertical ? sheetRange(table.sheet, r, table.c1) : sheetRange(table.sheet, table.r1, c);
  const target = sheetRange(table.sheet, r, c);
  return {
    target,
    value: valueAt(target),
    note:
      `${call.function}: 検索値 ${shownLookupValue(key)} は ${cellName(matched.sheet, matched.addr)}` +
      `、返した値は ${cellName(target.sheet, target.addr)}（${estimatedFromSaved}）`,
  };
}
/** The position match XLOOKUP and XMATCH ask for: match mode 0, -1, 1 or 2, searched backwards for -1 or -2. */
function xMatchMode(modeArg: LookupArgumentDto | undefined, searchArg: LookupArgumentDto | undefined) {
  const mode = argumentNumber(modeArg, 0),
    search = argumentNumber(searchArg, 1);
  const match: LookupMatch | undefined = (
    { 0: 'exact', [-1]: 'smaller', 1: 'larger', 2: 'wildcard' } as Record<number, LookupMatch>
  )[mode ?? NaN];
  return match && search !== null && [1, -1, 2, -2].includes(search) ? { match, reverse: search < 0 } : null;
}
function isVector(range: SheetRange): boolean {
  return range.r1 === range.r2 || range.c1 === range.c2;
}
function xlookup(call: LookupCallDto): LookupEstimate {
  const [keyArg, lookupArg, returnArg, , modeArg, searchArg] = call.arguments;
  const key = argumentValue(keyArg),
    lookup = argumentRange(lookupArg),
    results = argumentRange(returnArg),
    mode = xMatchMode(modeArg, searchArg);
  if (!key || !lookup || !results || !mode || !isVector(lookup)) return noEstimate;
  const position = findPosition(lookup, key, mode.match, mode.reverse);
  if (position < 0) return notFound(call.function, key, lookup);
  const vertical = lookup.c1 === lookup.c2;
  const matched = slice(lookup, vertical, position)!;
  const target = slice(results, vertical, position);
  if (!target) return noEstimate;
  return {
    target,
    value: valueAt(target),
    note:
      `XLOOKUP: 検索値 ${shownLookupValue(key)} は ${cellName(matched.sheet, matched.addr)}` +
      `、返した値は ${cellName(target.sheet, target.addr)}（${estimatedFromSaved}）`,
  };
}
/** MATCH and XMATCH: the matched cell, and its position counted from 1 as the value. */
function matchLookup(call: LookupCallDto): LookupEstimate {
  const [keyArg, arrayArg, modeArg, searchArg] = call.arguments;
  const key = argumentValue(keyArg),
    array = argumentRange(arrayArg);
  let mode: { match: LookupMatch; reverse: boolean } | null;
  if (call.function === 'XMATCH') mode = xMatchMode(modeArg, searchArg);
  else {
    const type = argumentNumber(modeArg, 1);
    mode =
      type === null ? null : { match: type === 0 ? 'wildcard' : type > 0 ? 'ascending' : 'descending', reverse: false };
  }
  if (!key || !array || !mode || !isVector(array)) return noEstimate;
  const position = findPosition(array, key, mode.match, mode.reverse);
  if (position < 0) return notFound(call.function, key, array);
  const target = slice(array, array.c1 === array.c2, position)!;
  return {
    target,
    value: { kind: 'number', number: position + 1 },
    note:
      `${call.function}: 検索値 ${shownLookupValue(key)} は ${cellName(target.sheet, target.addr)}` +
      `（${position + 1}番目、${estimatedFromSaved}）`,
  };
}
/** INDEX: the cell (or whole row or column, for 0) at a row and column of the range, counted from 1. */
function indexLookup(call: LookupCallDto): LookupEstimate {
  const [arrayArg, rowArg, columnArg] = call.arguments;
  const array = argumentRange(arrayArg);
  let row = argumentNumber(rowArg, NaN),
    column = argumentNumber(columnArg, NaN);
  if (!array || row === null || column === null || call.arguments.length > 3) return noEstimate;
  if (columnArg === undefined) {
    // INDEX(row of cells, n) counts along the row; a block with only a row number gives the whole row.
    if (array.r1 === array.r2) [row, column] = [1, row];
    else column = array.c1 === array.c2 ? 1 : 0;
  }
  if (!Number.isFinite(row) || !Number.isFinite(column)) return noEstimate;
  const r1 = row ? array.r1 + row - 1 : array.r1,
    r2 = row ? r1 : array.r2,
    c1 = column ? array.c1 + column - 1 : array.c1,
    c2 = column ? c1 : array.c2;
  if (row < 0 || column < 0 || r2 > array.r2 || c2 > array.c2)
    return {
      ...noEstimate,
      note: `INDEX: 行・列の番号が ${cellName(array.sheet, array.addr)} の外です（${estimatedFromSaved}）`,
    };
  const target = sheetRange(array.sheet, r1, c1, r2, c2);
  return {
    target,
    value: valueAt(target),
    note: `INDEX: ${cellName(array.sheet, array.addr)} の中の ${cellName(target.sheet, target.addr)} を返したと${estimatedFromSaved}`,
  };
}
/** OFFSET: the base moved by rows and columns, as tall and wide as asked or as the base. */
function offsetLookup(call: LookupCallDto): LookupEstimate {
  const [baseArg, rowsArg, columnsArg, heightArg, widthArg] = call.arguments;
  const base = argumentRange(baseArg);
  if (!base) return noEstimate;
  const rows = argumentNumber(rowsArg, 0),
    columns = argumentNumber(columnsArg, 0),
    height = argumentNumber(heightArg, base.r2 - base.r1 + 1),
    width = argumentNumber(widthArg, base.c2 - base.c1 + 1);
  if (rows === null || columns === null || !height || !width || height < 1 || width < 1) return noEstimate;
  const r1 = base.r1 + rows,
    c1 = base.c1 + columns,
    r2 = r1 + height - 1,
    c2 = c1 + width - 1;
  if (r1 < 1 || c1 < 1 || r2 > lastExcelRow || c2 > lastExcelColumn)
    return { ...noEstimate, note: `OFFSET: ずらした先がシートの外です（${estimatedFromSaved}）` };
  const target = sheetRange(base.sheet, r1, c1, r2, c2);
  return {
    target,
    value: valueAt(target),
    note:
      `OFFSET: ${cellName(base.sheet, base.addr)} から ${rows}行・${columns}列ずらした ` +
      `${cellName(target.sheet, target.addr)} を指していたと${estimatedFromSaved}`,
  };
}
function estimateLookup(call: LookupCallDto): LookupEstimate {
  switch (call.function) {
    case 'VLOOKUP':
    case 'HLOOKUP':
      return tableLookup(call, call.function === 'VLOOKUP');
    case 'XLOOKUP':
      return xlookup(call);
    case 'MATCH':
    case 'XMATCH':
      return matchLookup(call);
    case 'INDEX':
      return indexLookup(call);
    case 'OFFSET':
      return offsetLookup(call);
    default:
      return noEstimate;
  }
}

// ---- The formula ------------------------------------------------------------------------------------

/**
 * The cells the formula's lookups used, as references, and a note for each. Also the functions whose calls were all
 * followed, so their "decided at calculation time" reason can give way to the estimate.
 */
function lookupEstimates(formula: IndexedFormula) {
  const refs: SheetRange[] = [],
    notes: string[] = [];
  const unfollowed = new Set<string>(),
    followed = new Set<string>();
  const saved = savedLookupValue(cell(formula.sheet, formula.addr));
  for (const call of formula.lookups ?? []) {
    const estimate = estimateLookup(call);
    let note = estimate.note;
    if (note && call.whole && saved && estimate.value && compareLookupValues(saved, estimate.value) !== 0)
      note += `。保存値 ${shownLookupValue(saved)} と合わないため、推定が外れている可能性があります`;
    if (note) notes.push(note);
    (estimate.target ? followed : unfollowed).add(call.function);
    const target = estimate.target;
    if (target && !formula.refs.some(r => r.sheet === target.sheet && r.addr === target.addr))
      refs.push({ ...target, alias: call.function + '（保存値から）' });
  }
  for (const fn of unfollowed) followed.delete(fn);
  return { refs, notes, followed };
}
const tracedFormulas = new WeakMap<IndexedFormula, IndexedFormula>();
/** The formula's references and notes, with the cells its lookups used added from the saved values. */
function tracedFormula(sheet: string, addr: string): IndexedFormula | undefined {
  const formula = book.index.get(cellId(sheet, addr));
  if (!formula?.lookups?.length) return formula;
  let traced = tracedFormulas.get(formula);
  if (!traced) {
    const { refs, notes, followed } = lookupEstimates(formula);
    const kept = formula.warnings.filter(w => ![...followed].some(fn => w === fn + ': 動的に決まる参照は未確定'));
    traced =
      refs.length || notes.length
        ? { ...formula, refs: [...formula.refs, ...refs], warnings: [...kept, ...notes] }
        : formula;
    tracedFormulas.set(formula, traced);
  }
  return traced;
}
