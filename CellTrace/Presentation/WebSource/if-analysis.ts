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
    ? '分岐の推定: 判定不可（真偽値の定数または単一セルのみ対応）'
    : `保存値による分岐の推定: ${value ? '真の場合' : '偽の場合'}（実際の分岐は未確認）`;
}
/** The branch the saved values point to: a TRUE/FALSE constant, or a single cell's saved TRUE/FALSE. */
function ifEstimateValue(item: DeepReadonly<WireIf>): boolean | null {
  let value = item.booleanLiteral;
  if (value == null && item.booleanCell?.sheet && item.booleanCell.addr) {
    const saved = cell(item.booleanCell.sheet, item.booleanCell.addr);
    if (saved && (saved.valueState === 'input' || saved.valueState === 'cached') && saved.valueType === 'Boolean') {
      if (/^true$/i.test(saved.value ?? '')) value = true;
      else if (/^false$/i.test(saved.value ?? '')) value = false;
    }
  }
  return value ?? null;
}
