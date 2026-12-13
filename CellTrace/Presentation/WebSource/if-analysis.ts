'use strict';
// An IF formula's parts in the cell details: its condition with saved values, the branch the saved values point to,
// and the references each branch reads.

function renderIfAnalysis(sheet: string, snapshot: CellDto | undefined) {
  const ifs = snapshot?.analysis?.ifs ?? [];
  $('if-analysis').hidden = !snapshot?.formula || ifs.length === 0;
  const content = $('if-analysis-content');
  content.replaceChildren();
  if (!snapshot?.formula || !ifs.length) return;
  const formula = snapshot.formula;
  content.append(
    el(
      'p',
      '各分岐の参照を含みます。未確定の参照は一覧に含まれない場合があります。推定は保存値によるもので、実際の分岐を保証しません。',
    ),
    ...ifs.map((item, index) => ifSection(item, index, formula, sheet)),
  );
}
/** One IF: as written, its condition with saved values, the estimated branch and each part's references. */
function ifSection(item: DeepReadonly<WireIf>, index: number, formula: string, sheet: string): HTMLElement {
  const section = el('section');
  section.className = 'if-branch';
  const original = el('code', formula.slice(item.start, item.start + item.length));
  original.className = 'if-formula';
  const value = ifEstimateValue(item);
  const estimate = el('p', ifEstimate(value));
  estimate.className = 'if-estimate';
  estimate.setAttribute('data-state', value === null ? 'unknown' : 'estimated');
  section.append(el('h4', `IF ${index + 1}`), original, ifConditionLine(item.condition, formula, sheet), estimate);
  for (const [label, part] of [
    ['条件', item.condition],
    ['真の場合', item.whenTrue],
    ['偽の場合', item.whenFalse],
  ] as const)
    section.append(ifReferenceLine(label, part, sheet));
  return section;
}
/** The condition with the saved values put in, linking each value to its cell. */
function ifConditionLine(condition: DeepReadonly<WireIfPart>, formula: string, sheet: string): HTMLElement {
  const line = el('p');
  line.className = 'if-condition';
  line.append(el('span', '条件（保存値を代入）: '));
  const end = condition.start + condition.length;
  if (!condition.length) {
    line.append(el('span', '表示できません'));
    return line;
  }
  const operands = condition.operands
    .filter(o => o.start >= condition.start && o.start + o.length <= end)
    .map(o => ({ ...o, start: o.start - condition.start }));
  const parts = formulaValueParts(formula.slice(condition.start, end), operands, cell, formulaContext(sheet));
  line.append(...parts.map(p => formulaPart(p, sheet, true)));
  return line;
}
/** The references one part of the IF reads, INDIRECT's saved targets included. */
function ifReferenceLine(label: string, part: DeepReadonly<WireIfPart>, sheet: string): HTMLElement {
  const refs = part.refs.flatMap(ifReference);
  const indirect = indirectReferences({ refs, warnings: [], operands: part.operands }, cell, formulaContext(sheet));
  const all = [...refs, ...indirect];
  const line = el('p');
  line.className = 'if-reference';
  line.append(el('strong', `${label}: `));
  if (!all.length) line.append(el('span', '検出した参照なし'));
  for (const [i, ref] of all.entries()) {
    if (i) line.append(el('span', '、'));
    line.append(ifReferenceLink(ref, sheet));
  }
  return line;
}
function ifReferenceLink(ref: FormulaReferenceDto, sheet: string): HTMLElement {
  if (ref.literal != null) return el('span', `${ref.alias}（定数: ${ref.literal}）`);
  const name = (ref.alias ? ref.alias + ' → ' : '') + cellName(ref.sheet, ref.addr);
  if (book.reportMode && !sheetKey(ref.sheet)) return el('span', name + '（出力対象外）');
  return formulaPart({ text: name, sheet: ref.sheet, address: a1(ref.r1, ref.c1), range: ref.addr }, sheet, true);
}
function ifReference(ref: DeepReadonly<WireReference>): FormulaReferenceDto[] {
  if (ref.literal != null && ref.alias != null) return [{ alias: ref.alias, literal: ref.literal }];
  if (!ref.sheet || !ref.addr) return [];
  return [{ sheet: ref.sheet, addr: ref.addr, r1: ref.r1, r2: ref.r2, c1: ref.c1, c2: ref.c2, alias: ref.alias }];
}
function ifEstimate(value: boolean | null) {
  return value == null
    ? '分岐の推定: 判定不可（条件の保存値がないか、比較・AND・OR・NOT・ISBLANKなどで書かれていない条件）'
    : `保存値による分岐の推定: ${value ? '真の場合' : '偽の場合'}（実際の分岐は未確認）`;
}
/** The branch the saved values point to, from the condition tested against them; null when it cannot be told. */
function ifEstimateValue(item: DeepReadonly<WireIf>): boolean | null {
  return item.test ? conditionResult(item.test) : null;
}

// ---- Testing a condition against the saved values ---------------------------------------------------

/** A value a condition reads: a saved value, an empty cell, or null when it is not known. */
type TestValue = LookupValue | 'blank';

function isBlankCell(item: CellDto | undefined): boolean {
  return !item?.formula && (item?.value == null || item.value === '');
}
function testValue(arg: LookupArgumentDto): TestValue | null {
  const r = arg.reference;
  if (!r?.sheet) return argumentValue(arg);
  const item = cell(r.sheet, a1(r.r1, r.c1));
  if (isBlankCell(item)) return 'blank';
  return item!.valueState === 'input' || item!.valueState === 'cached' ? savedLookupValue(item) : null;
}
/** What an empty cell counts as next to the other value: 0, empty text or FALSE. */
function blankAs(other: LookupValue): LookupValue {
  if (other.kind === 'number') return { kind: 'number', number: 0 };
  return other.kind === 'text' ? { kind: 'text', text: '' } : { kind: 'boolean', boolean: false };
}
const excelKindOrder = { number: 0, text: 1, boolean: 2 } as const;
/** Excel's order: numbers before text before TRUE/FALSE; text ignores case; an empty cell is 0, "" or FALSE. */
function excelCompare(a: TestValue, b: TestValue): number {
  if (a === 'blank' && b === 'blank') return 0;
  const x = a === 'blank' ? blankAs(b as LookupValue) : a;
  const y = b === 'blank' ? blankAs(x) : b;
  if (x.kind !== y.kind) return excelKindOrder[x.kind] < excelKindOrder[y.kind] ? -1 : 1;
  return compareLookupValues(x, y) ?? 0;
}
function conditionResult(test: IfTestDto): boolean | null {
  const values = test.values ?? [];
  switch (test.op) {
    case 'AND':
    case 'OR': {
      // OR is TRUE as soon as one test is, AND is FALSE as soon as one is; otherwise every test must be known.
      const decisive = test.op === 'OR';
      const results = (test.tests ?? []).map(conditionResult);
      if (results.includes(decisive)) return decisive;
      return results.includes(null) ? null : !decisive;
    }
    case 'NOT': {
      const result = test.tests?.[0] ? conditionResult(test.tests[0]) : null;
      return result == null ? null : !result;
    }
    case 'ISBLANK':
      if (values[0]?.literal != null) return false;
      return values[0]?.reference?.sheet
        ? isBlankCell(cell(values[0].reference.sheet, a1(values[0].reference.r1, values[0].reference.c1)))
        : null;
    case 'ISNUMBER':
    case 'ISTEXT': {
      const value = values[0] ? testValue(values[0]) : null;
      if (value == null) return null;
      return value !== 'blank' && value.kind === (test.op === 'ISNUMBER' ? 'number' : 'text');
    }
    case 'VALUE': {
      const value = values[0] ? testValue(values[0]) : null;
      if (value == null || value === 'blank') return value == null ? null : false;
      if (value.kind === 'boolean') return value.boolean;
      return value.kind === 'number' ? value.number !== 0 : null;
    }
  }
  const [left, right] = values.map(testValue);
  if (left == null || right == null) return null;
  const order = excelCompare(left, right);
  const results: Record<string, boolean> = {
    '=': order === 0,
    '<>': order !== 0,
    '<': order < 0,
    '>': order > 0,
    '<=': order <= 0,
    '>=': order >= 0,
  };
  return results[test.op] ?? null;
}

// ---- The branches in the reference tree ------------------------------------------------------------

/** How a reference sits in the cell's IF: the part it is in (for a single IF), and whether that branch went unused. */
interface BranchMark {
  part: string | null;
  unused: boolean;
}
function ifRefKey(ref: DeepReadonly<WireReference> | FormulaReferenceDto): string {
  return (ref.alias ?? '') + '|' + (ref.sheet ?? '').toUpperCase() + '!' + (ref.addr ?? '');
}
/**
 * For a formula with IFs, a function telling for each of its references the part of the IF it is in and whether
 * the saved values say it was not used: it is only in the branch the condition did not take, of some IF, and
 * nowhere else in the formula. Null for a formula without IFs.
 */
function ifBranchMarks(item: CellDto | undefined): ((ref: FormulaReferenceDto) => BranchMark | null) | null {
  const ifs = item?.analysis?.ifs;
  if (!ifs?.length) return null;
  const keys = (refs: readonly DeepReadonly<WireReference>[] | undefined) => new Set((refs ?? []).map(ifRefKey));
  const parts = ifs.map(i => ({
    condition: keys(i.condition.refs),
    whenTrue: keys(i.whenTrue.refs),
    whenFalse: keys(i.whenFalse.refs),
    outside: keys(i.outside),
    taken: ifEstimateValue(i),
  }));
  return ref => {
    const key = ifRefKey(ref);
    const unused = parts.some(
      p =>
        p.taken != null &&
        !p.outside.has(key) &&
        !p.condition.has(key) &&
        (p.taken ? p.whenFalse.has(key) && !p.whenTrue.has(key) : p.whenTrue.has(key) && !p.whenFalse.has(key)),
    );
    // With nested IFs "the true branch" would not say which IF, so the part is named only for a single one.
    const only = parts.length === 1 && !parts[0].outside.has(key) ? parts[0] : null;
    const names = only
      ? [
          only.condition.has(key) && '条件',
          only.whenTrue.has(key) && '真の場合',
          only.whenFalse.has(key) && '偽の場合',
        ].filter(name => name)
      : [];
    return names.length || unused ? { part: names.length ? names.join('・') : null, unused } : null;
  };
}
