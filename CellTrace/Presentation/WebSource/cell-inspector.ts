'use strict';
// The inspected cell's details: address, value, formula, the formula with values, notes and the sheet tabs.

const sourcePreview = new SourcePreview(cell, display);

function renderSelection(sheet: string, addr: string, c: CellDto | undefined, refs: readonly FormulaReferenceDto[]) {
  sourcePreview.clear();
  renderPinButton();
  renderCellSummary(sheet, addr, c);
  renderReferenceModes(sheet, addr, refs);
  if (!formulaListIsOpen()) renderSheetTabs(sheet);
}
function renderCellSummary(sheet: string, addr: string, c: CellDto | undefined) {
  $('sheet-title').textContent = sheet;
  $('summary').setAttribute('data-state', c?.valueState ?? 'blank');
  $('address').value = cellName(sheet, addr);
  $('address').removeAttribute('aria-invalid');
  $('selected').textContent = cellName(sheet, addr);
  $('value').textContent = display(c);
  $('formula').textContent = c?.formula ?? 'なし';
  const unresolved = c?.analysis?.unresolvedReferences ?? [];
  $('formula-warning').hidden = !unresolved.length;
  $('formula-warning').textContent = unresolved.length ? '参照未確定: ' + unresolved.join(' ／ ') : '';
  renderCopyButtons(c);
  $('formula-preview-panel').hidden = !c?.formula;
  renderFormulaValueLinks(sheet, c);
  renderIfAnalysis(sheet, c);
  renderAnnotations(c?.annotations);
  $('vstatus').textContent = valueStateLabel(c);
}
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
        ...formulaValueParts(expression, operands, cell, context).map(p => formulaValuePart(p, sheet)),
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
          formulaValuePart({ text: label, sheet: ref.sheet, address: a1(ref.r1, ref.c1), range: ref.addr }, sheet),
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
function valueStateLabel(c: CellDto | undefined): string {
  if (!c || c.valueState === 'blank') return '空白セル';
  if (c.valueState === 'cached') return '保存済みの結果';
  if (c.valueState === 'missingCache') return '保存値を取得できません';
  return '入力値';
}
/** The origin button and the sources / trace / impact tabs with their counts. */
function renderReferenceModes(sheet: string, addr: string, refs: readonly FormulaReferenceDto[]) {
  const origin = nav.origin ?? here();
  $('origin').disabled = cellId(sheet, addr) === cellId(origin.sheet, origin.addr);
  $('sources').setAttribute('aria-pressed', String(nav.mode === 'src'));
  $('trace').setAttribute('aria-pressed', String(nav.mode === 'trace'));
  $('impact').setAttribute('aria-pressed', String(nav.mode === 'impact'));
  setTabCount('sources', '参照元', refs.length);
  const point = pt(addr);
  if (point) updateImpactCount(sheet, point);
}
/** One tab per sheet: the current one marked, and the ones holding highlighted cells marked with a dot. */
function renderSheetTabs(sheet: string) {
  const highlight = currentGridHighlight();
  $('tabs').replaceChildren(
    ...[...book.sheets.values()].map(x => {
      const b = button(x.name, () => openSheet(x));
      b.setAttribute('aria-current', String(x.name === sheet));
      markSheetButton(b, {
        name: x.name,
        hidden: x.isHidden === true,
        referenced: highlight.sourceSheets.has(x.name),
        dependent: highlight.dependentSheets.has(x.name),
      });
      return b;
    }),
  );
}
function renderFormulaValueLinks(currentSheet: string, cellSnapshot: CellDto | undefined) {
  const parts = cellSnapshot?.formula
    ? formulaValueParts(cellSnapshot.formula, cellSnapshot.analysis?.operands, cell, {
        sheet: currentSheet,
        sheetName: name => book.sheets.get(norm(name))?.name ?? null,
      })
    : [];
  $('formula-preview').replaceChildren(...parts.map(part => formulaValuePart(part, currentSheet)));
}
/** Plain text, or a link to the cell or range the part came from. */
function formulaValuePart(part: ReturnType<typeof formulaValueParts>[number], currentSheet: string): HTMLElement {
  if (!part.sheet || !part.address) return el('span', part.text);
  const name = cellName(part.sheet, part.address);
  const { sheet, address } = part;
  const range = part.range ? rect(part.range) : null;
  const link = button(part.text, () => go(state(sheet, address), { focusGrid: true, range }));
  link.className = 'formula-value-link';
  link.title = range ? cellName(sheet, range.addr) : name;
  link.setAttribute('aria-label', part.text + '：' + link.title + 'へ移動');
  sourcePreview.bind(link, { sheet, addr: address }, currentSheet);
  return link;
}
function renderAnnotations(annotations: CellDto['annotations']) {
  $('annotations-panel').hidden = !annotations?.length;
  $('annotations-list').replaceChildren(
    ...(annotations ?? []).map(annotation => {
      const entry = el('article');
      entry.className = annotation.isReply ? 'annotation reply' : 'annotation';
      const type = annotation.kind === 'note' ? 'メモ' : annotation.isReply ? '返信' : 'コメント';
      const head = el('div', type + (annotation.author ? ' · ' + annotation.author : ''));
      head.className = 'annotation-label';
      const body = el('p', annotation.text);
      body.className = 'annotation-text';
      entry.append(head, body);
      return entry;
    }),
  );
}
