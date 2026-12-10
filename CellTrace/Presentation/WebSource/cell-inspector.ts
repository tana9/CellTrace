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
  renderCopyButtons(c);
  $('formula-preview-panel').hidden = !c?.formula;
  renderFormulaValueLinks(sheet, c);
  renderAnnotations(c?.annotations);
  $('vstatus').textContent = valueStateLabel(c);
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
