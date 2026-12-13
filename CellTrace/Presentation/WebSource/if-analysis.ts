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
  const branches = ifBranchEstimates(snapshot);
  content.append(
    el(
      'p',
      '各分岐の参照を含みます。未確定の参照は一覧に含まれない場合があります。推定は保存値によるもので、実際の分岐を保証しません。',
    ),
    ...ifs.map((item, index) => ifSection(item, index, formula, sheet, branches[index])),
  );
}
/** One IF: as written, its condition with saved values, the estimated branch and each part's references. */
function ifSection(
  item: DeepReadonly<WireIf>,
  index: number,
  formula: string,
  sheet: string,
  branch: BranchEstimate,
): HTMLElement {
  const section = el('section');
  section.className = 'if-branch';
  const original = el('code', formula.slice(item.start, item.start + item.length));
  original.className = 'if-formula';
  const estimate = el('p', ifEstimate(branch.taken, branch.byResult));
  estimate.className = 'if-estimate';
  estimate.setAttribute('data-state', branch.taken === null ? 'unknown' : 'estimated');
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
  if (!condition.length) {
    line.append(el('span', '表示できません'));
    return line;
  }
  line.append(...ifConditionParts(condition, formula, sheet).map(p => formulaPart(p, sheet, true)));
  return line;
}
/** The condition's text in pieces, with the saved values put in where the analysis marked them. */
function ifConditionParts(condition: DeepReadonly<WireIfPart>, formula: string, sheet: string): FormulaValuePart[] {
  const end = condition.start + condition.length;
  if (!condition.length) return [];
  const operands = condition.operands
    .filter(o => o.start >= condition.start && o.start + o.length <= end)
    .map(o => ({ ...o, start: o.start - condition.start }));
  return formulaValueParts(formula.slice(condition.start, end), operands, cell, formulaContext(sheet));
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
function ifEstimate(value: boolean | null, byResult = false) {
  if (value == null)
    return '分岐の推定: 判定不可（条件の保存値がないか、比較・AND・OR・NOT・ISBLANKなどで書かれていない条件で、結果の保存値からも決まらない）';
  const taken = value ? '真の場合' : '偽の場合';
  const reason = byResult ? `（結果の保存値が${value ? '偽の場合' : '真の場合'}の値と違うため）` : '';
  return `保存値による分岐の推定: ${taken}${reason}（実際の分岐は未確認）`;
}
/** The branch an IF took as far as the saved values tell, and whether that came from the result, not the condition. */
interface BranchEstimate {
  taken: boolean | null;
  byResult: boolean;
}
/**
 * Every IF's branch in the formula's order. The condition is tested first. When it cannot be, and the IF's result is
 * the cell's saved value (it is the whole formula, or the branch its outer IF took), a branch whose value differs
 * from that result was not taken, so the other one was.
 */
function ifBranchEstimates(item: CellDto): BranchEstimate[] {
  const estimates: BranchEstimate[] = [];
  for (const branch of item.analysis?.ifs ?? []) {
    const taken = ifEstimateValue(branch);
    const parent = branch.parent != null ? estimates[branch.parent] : undefined;
    const resultIsCell = branch.whole || (parent?.taken != null && parent.taken === branch.inTrueBranch);
    const byResult = taken == null && resultIsCell ? branchFromResult(item, branch) : null;
    estimates.push({ taken: taken ?? byResult, byResult: byResult != null });
  }
  return estimates;
}
/** An IF returns what its branch gives; an empty cell there gives 0. */
function branchValue(arg: LookupArgumentDto | undefined): LookupValue | null {
  const value = arg ? testValue(arg) : null;
  return value === 'blank' ? { kind: 'number', number: 0 } : value;
}
function sameValue(a: LookupValue, b: LookupValue): boolean {
  if (a.kind !== b.kind) return false;
  return a.kind === 'text' ? a.text === (b as typeof a).text : compareLookupValues(a, b) === 0;
}
function branchFromResult(item: CellDto, branch: DeepReadonly<WireIf>): boolean | null {
  const result = item.valueState === 'cached' ? savedLookupValue(item) : null;
  if (!result) return null;
  const whenTrue = branchValue(branch.trueValue),
    whenFalse = branchValue(branch.falseValue);
  const trueDiffers = whenTrue != null && !sameValue(whenTrue, result);
  const falseDiffers = whenFalse != null && !sameValue(whenFalse, result);
  if (trueDiffers === falseDiffers) return null;
  return falseDiffers;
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

// ---- IFs in the reference tree ------------------------------------------------------------------------

/** Where each IF sits: the IFs inside no other, and for each IF those written directly in its three parts. */
interface IfShape {
  roots: number[];
  inside: number[][][];
}
function ifShape(ifs: readonly DeepReadonly<WireIf>[]): IfShape {
  const roots: number[] = [];
  const inside = ifs.map(() => [[], [], []] as number[][]);
  const within = (outer: { start: number; length: number }, item: DeepReadonly<WireIf>) =>
    outer.length > 0 && outer.start <= item.start && item.start + item.length <= outer.start + outer.length;
  ifs.forEach((item, i) => {
    // The formula lists an IF after the ones around it, so the nearest earlier IF holding it is its own.
    for (let j = i - 1; j >= 0; j--) {
      const part = [ifs[j].condition, ifs[j].whenTrue, ifs[j].whenFalse].findIndex(p => within(p, item));
      if (part >= 0) {
        inside[j][part].push(i);
        return;
      }
    }
    roots.push(i);
  });
  return { roots, inside };
}
const ifPartNames = ['条件', '真の場合', '偽の場合'] as const;
/** The analysis's note that some references are used only on some branches; the IF rows show that instead. */
const ifAdvisory = '分岐によっては使われない参照を含みます';
/** The references written in one part itself, not in an IF inside it. */
function ifOwnReferences(part: DeepReadonly<WireIfPart>): FormulaReferenceDto[] {
  return (part.ownRefs ?? part.refs).flatMap(ifReference);
}
/** How a reference is told apart from another: its name, sheet and address. */
function ifRefKey(ref: DeepReadonly<WireReference> | FormulaReferenceDto): string {
  return (ref.alias ?? '') + '|' + (ref.sheet ?? '').toUpperCase() + '!' + (ref.addr ?? '');
}
/** The condition as text with the saved values put in, such as 11,240>0. */
function ifConditionText(item: DeepReadonly<WireIf>, formula: string, sheet: string): string {
  return ifConditionParts(item.condition, formula, sheet)
    .map(part => part.text)
    .join('');
}
/** One IF's branch in a few words: the branch, how it was told, or that it could not be. */
function ifBranchText(branch: BranchEstimate): string {
  if (branch.taken == null) return '分岐は判定不可';
  return (branch.taken ? '真の場合' : '偽の場合') + (branch.byResult ? '（推定・結果の値から）' : '（推定）');
}
