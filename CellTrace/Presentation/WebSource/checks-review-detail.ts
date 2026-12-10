// The detail shown for a cell the formula pattern review flagged.
function reviewKind(finding: FormulaReviewDto): string {
  return finding.kind === 'manualNumber' ? '数式ではなく数値' : '前後と数式が違う';
}
function renderReviewDetail(
  sheet: string,
  finding: FormulaReviewDto | undefined,
  select: (cell: CellKey) => void,
): void {
  const panel = $('review-detail');
  panel.hidden = !finding;
  if (!finding) {
    panel.replaceChildren();
    return;
  }
  const context = el('div');
  context.append(
    el('span', '比較したセル：'),
    ...[finding.above, finding.below].map(addr => button(addr, () => select({ sheet, addr }))),
  );
  const pattern = el('div');
  pattern.append(el('span', '前後と同じパターンなら：'), el('code', finding.expectedFormula));
  panel.replaceChildren(el('strong', '要確認：' + reviewKind(finding)), pattern, context);
}
