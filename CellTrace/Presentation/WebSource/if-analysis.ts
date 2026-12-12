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
  const context = { sheet, sheetName: (name: string) => book.sheets.get(norm(name))?.name ?? null };
  content.append(
    el(
      'p',
      '各分岐の参照を含みます。未確定の参照は一覧に含まれない場合があります。推定は保存値によるもので、実際の分岐を保証しません。',
    ),
  );
  for (const [index, item] of ifs.entries()) {
    const section = el('section');
    section.className = 'if-branch';
    const written = formula.slice(item.start, item.start + item.length);
    const heading = el('h4', `IF ${index + 1}`);
    const original = el('code', written);
    original.className = 'if-formula';
    section.append(heading, original);
    const condition = item.condition;
    const expression = condition.length > 0 ? formula.slice(condition.start, condition.start + condition.length) : '';
    const operands = condition.operands
      .filter(o => o.start >= condition.start && o.start + o.length <= condition.start + condition.length)
      .map(o => ({ ...o, start: o.start - condition.start }));
    const conditionLine = el('p');
    conditionLine.className = 'if-condition';
    conditionLine.append(el('span', '条件（保存値を代入）: '));
    if (expression)
      conditionLine.append(
        ...formulaValueParts(expression, operands, cell, context).map(p => formulaPart(p, sheet, true)),
      );
    else conditionLine.append(el('span', '表示できません'));
    const estimate = el('p', ifEstimate(item));
    estimate.className = 'if-estimate';
    estimate.setAttribute('data-state', ifEstimateValue(item) === null ? 'unknown' : 'estimated');
    section.append(conditionLine, estimate);
    for (const [label, part] of [
      ['条件', item.condition],
      ['真の場合', item.whenTrue],
      ['偽の場合', item.whenFalse],
    ] as const) {
      const refs = part.refs.flatMap(ifReference);
      const indirect = indirectReferences({ refs, warnings: [], operands: part.operands }, cell, context);
      const line = el('p');
      line.className = 'if-reference';
      line.append(el('strong', `${label}: `));
      const all = [...refs, ...indirect];
      if (!all.length) line.append(el('span', '検出した参照なし'));
      for (const [i, ref] of all.entries()) {
        if (i) line.append(el('span', '、'));
        if (ref.literal != null) {
          line.append(el('span', `${ref.alias}（定数: ${ref.literal}）`));
          continue;
        }
        const label = (ref.alias ? ref.alias + ' → ' : '') + cellName(ref.sheet, ref.addr);
        if (book.reportMode && !sheetKey(ref.sheet)) {
          line.append(el('span', label + '（出力対象外）'));
          continue;
        }
        line.append(
          formulaPart({ text: label, sheet: ref.sheet, address: a1(ref.r1, ref.c1), range: ref.addr }, sheet, true),
        );
      }
      section.append(line);
    }
    content.append(section);
  }
}
function ifReference(ref: DeepReadonly<WireReference>): FormulaReferenceDto[] {
  if (ref.literal != null && ref.alias != null) return [{ alias: ref.alias, literal: ref.literal }];
  if (!ref.sheet || !ref.addr) return [];
  return [{ sheet: ref.sheet, addr: ref.addr, r1: ref.r1, r2: ref.r2, c1: ref.c1, c2: ref.c2, alias: ref.alias }];
}
function ifEstimate(item: DeepReadonly<import('./generated/if-analysis').IfAnalysis>) {
  const value = ifEstimateValue(item);
  return value == null
    ? '分岐の推定: 判定不可（真偽値の定数または単一セルのみ対応）'
    : `保存値による分岐の推定: ${value ? '真の場合' : '偽の場合'}（実際の分岐は未確認）`;
}
function ifEstimateValue(item: DeepReadonly<import('./generated/if-analysis').IfAnalysis>): boolean | null {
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
