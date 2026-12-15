'use strict';
// The inspected cell's details: address, value, formula, the formula with values, notes and the sheet tabs.

const sourcePreview = new SourcePreview(cell, display);

function renderSelection(sheet: string, addr: string, c: CellDto | undefined, refs: readonly FormulaReferenceDto[]) {
  sourcePreview.clear();
  renderPinButton();
  if (pinnedCells.size) renderPinnedCells();
  renderCellSummary(sheet, addr, c);
  renderReferenceModes(sheet, addr, refs);
  if (!formulaListIsOpen()) renderSheetTabs(sheet);
}
function renderCellSummary(sheet: string, addr: string, c: CellDto | undefined) {
  $('sheet-title').textContent = sheet;
  $('summary').setAttribute('data-state', c?.valueState ?? 'blank');
  // Going through search matches from the box keeps the query in it.
  if (!cellSearchBrowsing) $('address').value = cellName(sheet, addr);
  $('address').removeAttribute('aria-invalid');
  $('selected').textContent = cellName(sheet, addr);
  $('value').textContent = display(c);
  const unresolved =
    book.index.get(cellId(sheet, addr))?.unresolvedReferences ?? c?.analysis?.unresolvedReferences ?? [];
  $('formula-warning').hidden = !unresolved.length;
  $('formula-warning').textContent = unresolved.length
    ? (hasUnknownReferences(unresolved) ? '追えない参照: ' : '') + unresolved.join(' ／ ')
    : '';
  $('formula-preview-panel').hidden = !c?.formula;
  renderFormulaLinks(sheet, c);
  renderAnnotations(c?.annotations);
  $('vstatus').textContent = valueStateLabel(c);
}
function valueStateLabel(c: CellDto | undefined): string {
  if (!c || c.valueState === 'blank') return '空白セル';
  if (c.valueState === 'cached') return '保存済みの結果';
  if (c.valueState === 'missingCache') return '保存値を取得できません';
  return '入力値';
}
/**
 * The origin button, named with the cell it goes back to: the cell opened first or last moved to from the address box.
 * And the sources / dependents tabs with their counts.
 */
function renderReferenceModes(sheet: string, addr: string, refs: readonly FormulaReferenceDto[]) {
  const origin = nav.origin ?? here();
  const originName = cellName(origin.sheet, origin.addr);
  const originButton = $('origin') as HTMLButtonElement;
  originButton.disabled = cellId(sheet, addr) === cellId(origin.sheet, origin.addr);
  originButton.textContent = '起点 ' + originName + ' へ';
  originButton.title = originButton.disabled
    ? '今いるセルが起点です（ブックを開いたセルか、番地欄で移動したセル）'
    : '起点のセル ' + originName + ' へ戻ります（ブックを開いたセルか、番地欄で移動したセル）';
  $('sources').setAttribute('aria-pressed', String(nav.mode === 'src'));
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
/**
 * The formula and the formula with values, each with links to the cells it refers to. Tab stops on the
 * formula's links only, so each reference is reached once from the keyboard.
 */
function renderFormulaLinks(currentSheet: string, cellSnapshot: CellDto | undefined) {
  const formula = cellSnapshot?.formula;
  if (!formula) {
    $('formula').replaceChildren(el('span', 'なし'));
    $('formula-preview').replaceChildren();
    return;
  }
  const operands = cellSnapshot.analysis?.operands;
  const context = formulaContext(currentSheet);
  $('formula').replaceChildren(
    ...formulaReferenceParts(formula, operands, cell, context).map(part => formulaPart(part, currentSheet, true)),
  );
  $('formula-preview').replaceChildren(
    ...formulaValueParts(formula, operands, cell, context).map(part => formulaPart(part, currentSheet, false)),
  );
}
/** Plain text, or a link to the cell or range the part came from. */
function formulaPart(part: FormulaValuePart, currentSheet: string, tabStop: boolean): HTMLElement {
  if (part.external) {
    const external = el('span', part.text);
    external.className = 'formula-external';
    external.title = externalTitle(part.external);
    return external;
  }
  if (!part.sheet || !part.address) return el('span', part.text);
  const name = cellName(part.sheet, part.address);
  const { sheet, address } = part;
  const range = part.range ? rect(part.range) : null;
  const link = button(part.text, () => go(state(sheet, address), { focusGrid: true, range }));
  link.className = 'formula-value-link';
  if (!tabStop) link.tabIndex = -1;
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
