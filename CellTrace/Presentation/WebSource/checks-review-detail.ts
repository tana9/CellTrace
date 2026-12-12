// The detail shown for a cell the formula review flagged.
function reviewKind(finding: FormulaReviewDto): string {
  switch (finding.kind) {
    case 'manualNumber':
      return '数式ではなく数値';
    case 'sumRangeGap':
      return '合計範囲の外に数値';
    case 'sumIncludesSubtotal':
      return '小計を二重に合計';
    case 'circularReference':
      return '循環参照';
    default:
      return '前後と数式が違う';
  }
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
  const links = (label: string, cells: readonly string[]) => {
    const line = el('div');
    line.append(el('span', label), ...cells.map(addr => button(addr, () => select({ sheet, addr }))));
    return line;
  };
  const suggestion = (label: string) => {
    const line = el('div');
    line.append(el('span', label), el('code', finding.expectedFormula));
    return line;
  };
  const parts: HTMLElement[] = [el('strong', '要確認：' + reviewKind(finding))];
  if (finding.kind === 'sumRangeGap') {
    parts.push(links('範囲に入っていない数値：', finding.cells ?? []));
    if (finding.expectedFormula) parts.push(suggestion('範囲を広げると：'));
  } else if (finding.kind === 'circularReference') {
    const cells = finding.cells ?? [];
    if (cells.length) {
      const line = el('div');
      line.append(
        el('span', 'ループの他のセル：'),
        ...cells.map(name => {
          const bang = name.lastIndexOf('!');
          return button(name, () => select({ sheet: name.slice(0, bang), addr: name.slice(bang + 1) }));
        }),
      );
      parts.push(line);
    }
    parts.push(
      el(
        'div',
        cells.length
          ? 'これらのセルを経由して、この数式が自分自身を参照しています。'
          : 'この数式が自分自身を参照しています。',
      ),
    );
  } else if (finding.kind === 'sumIncludesSubtotal') {
    parts.push(links('範囲の中の小計：', finding.cells ?? []));
    parts.push(el('div', '小計の元のセルも範囲に入っているため、同じ値を2回足しています。'));
  } else {
    parts.push(suggestion('前後と同じパターンなら：'), links('比較したセル：', [finding.above, finding.below]));
  }
  panel.replaceChildren(...parts);
}
