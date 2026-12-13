'use strict';
// An IF formula in the cell details, nested as written: each IF with the branch the saved values point to, its
// condition as written and with the saved values put in, and each branch with the cells written in it.

function renderIfAnalysis(sheet: string, snapshot: CellDto | undefined) {
  const ifs = snapshot?.analysis?.ifs ?? [];
  $('if-analysis').hidden = !snapshot?.formula || ifs.length === 0;
  const content = $('if-analysis-content');
  content.replaceChildren();
  if (!snapshot?.formula || !ifs.length) return;
  const note = el('p', '分岐は保存値からの推定で、Excelが実際に選んだ分岐は確かめていません。');
  note.className = 'if-note';
  const shape = ifShape(ifs);
  const branches = ifBranchEstimates(snapshot);
  const context: IfContext = { ifs, shape, branches, formula: snapshot.formula, sheet };
  content.append(note, ...shape.roots.map(index => ifSection(context, index)));
}
interface IfContext {
  ifs: readonly DeepReadonly<WireIf>[];
  shape: IfShape;
  branches: BranchEstimate[];
  formula: string;
  sheet: string;
}
function formulaSlice(formula: string, part: { start: number; length: number }): string {
  return formula.slice(part.start, part.start + part.length);
}
/** One IF: a heading with its condition and branch, then the condition and both branches, nested IFs under theirs. */
function ifSection(context: IfContext, index: number): HTMLElement {
  const item = context.ifs[index];
  const branch = context.branches[index];
  const section = el('section');
  section.className = 'if-branch';
  const head = el('div');
  head.className = 'if-head';
  const estimate = el('span', ifBranchText(branch));
  estimate.className = 'if-estimate';
  estimate.setAttribute('data-state', branch.taken === null ? 'unknown' : 'estimated');
  head.append(el('h4', 'IF（' + formulaSlice(context.formula, item.condition) + '）'), estimate);
  const parts = el('ul');
  parts.className = 'if-parts';
  parts.append(...[item.condition, item.whenTrue, item.whenFalse].map((part, p) => ifPartRow(context, index, p, part)));
  section.append(head, parts);
  return section;
}
/**
 * The condition: as written, then with the saved values put in, each value linking to its cell. A branch: ✔ when
 * the saved values say it was taken, dimmed when not, then its formula and the cells written in it with their
 * values. IFs written in the part follow inside it.
 */
function ifPartRow(context: IfContext, index: number, p: number, part: DeepReadonly<WireIfPart>): HTMLElement {
  const { formula, sheet } = context;
  const taken = context.branches[index].taken;
  const row = el('li');
  row.className = 'if-part';
  const used = p > 0 && taken != null && taken === (p === 1);
  if (p > 0 && taken != null && !used) row.setAttribute('data-branch', 'unused');
  const mark = el('span', used ? '✔' : '');
  mark.className = 'if-mark';
  mark.setAttribute('aria-hidden', 'true');
  const label = el('strong', ifPartNames[p]);
  const line = el('div');
  line.className = 'if-line';
  line.append(mark, label);
  const inner = context.shape.inside[index][p];
  const written = formulaSlice(formula, part);
  if (p === 0) {
    const code = el('code', written || '表示できません');
    code.className = 'if-formula';
    line.append(code);
    if (written) {
      line.append(el('span', ' → '));
      for (const piece of ifConditionParts(part, formula, sheet)) line.append(formulaPart(piece, sheet, true));
    }
  } else {
    // A branch that is just a nested IF shows it below, and one that is just a cell shows the cell's link, not the
    // same thing twice.
    const onlyIf = inner.length === 1 && formulaSlice(formula, context.ifs[inner[0]]) === written.trim();
    const onlyCell = (p === 1 ? context.ifs[index].trueValue : context.ifs[index].falseValue)?.reference != null;
    if (!onlyCell) {
      const code = el('code', onlyIf ? '下のIF' : written || (p === 2 ? 'FALSE（省略）' : ''));
      code.className = 'if-formula';
      line.append(code);
    }
    for (const [i, ref] of ifPartReferences(context, index, p).entries()) {
      if (i || !onlyCell) line.append(el('span', ' '));
      line.append(ifReferenceLink(ref, sheet));
      const value = ifReferenceValue(ref);
      if (value != null) line.append(el('span', ' = ' + value));
    }
    if (p > 0 && taken != null && !used) {
      const unused = el('span', '使われない');
      unused.className = 'if-unused';
      line.append(unused);
    }
  }
  row.append(line, ...inner.map(i => ifSection(context, i)));
  return row;
}
/** The cells written in one branch itself, INDIRECT's saved targets included; those of IFs inside it are theirs. */
function ifPartReferences(context: IfContext, index: number, p: number): FormulaReferenceDto[] {
  const part = [context.ifs[index].condition, context.ifs[index].whenTrue, context.ifs[index].whenFalse][p];
  const inner = context.shape.inside[index][p].map(i => context.ifs[i]);
  const own = part.operands.filter(
    o => !inner.some(i => i.start <= o.start && o.start + o.length <= i.start + i.length),
  );
  const refs = ifOwnReferences(part);
  return [...refs, ...indirectReferences({ refs, warnings: [], operands: own }, cell, formulaContext(context.sheet))];
}
/** A single cell's saved value as the sheet shows it; nothing for a range or a constant. */
function ifReferenceValue(ref: FormulaReferenceDto): string | null {
  if (ref.literal != null || ref.r1 !== ref.r2 || ref.c1 !== ref.c2) return null;
  return display(cell(ref.sheet, a1(ref.r1, ref.c1)));
}
/** The condition's text in pieces, with the saved values put in where the analysis marked them; numbers grouped. */
function ifConditionParts(condition: DeepReadonly<WireIfPart>, formula: string, sheet: string): FormulaValuePart[] {
  const end = condition.start + condition.length;
  if (!condition.length) return [];
  const operands = condition.operands
    .filter(o => o.start >= condition.start && o.start + o.length <= end)
    .map(o => ({ ...o, start: o.start - condition.start }));
  return formulaValueParts(formula.slice(condition.start, end), operands, cell, formulaContext(sheet)).map(part =>
    part.address && /^-?\d+(\.\d+)?$/.test(part.text)
      ? { ...part, text: Number(part.text).toLocaleString('ja-JP', { maximumFractionDigits: 10 }) }
      : part,
  );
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
