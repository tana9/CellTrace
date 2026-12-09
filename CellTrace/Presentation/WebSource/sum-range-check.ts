type SumCheckTarget = Pick<SheetRange, 'sheet' | 'addr' | 'r1' | 'r2' | 'c1' | 'c2'>;
type SumCheckResult =
  | { kind: 'ok' | 'missing'; count: number; gaps: SumCheckTarget[] }
  | { kind: 'invalid' | 'different-lane' | 'ambiguous-sheet' | 'self' };
const singleLane = (b: Bounds) => b.r1 === b.r2 || b.c1 === b.c2;

function sumCheckTarget(c: CellDto | undefined): SumCheckTarget[] | null {
  const analysis = c?.analysis;
  if (!analysis?.hasStaticSumRanges || !analysis.refs.length || analysis.warnings.length) return null;
  const ranges = analysis.refs.filter((ref): ref is SheetRange => ref.literal == null && !!ref.sheet && !!ref.addr);
  return ranges.length === analysis.refs.length ? ranges : null;
}

function matchingSumLane(
  actual: readonly SumCheckTarget[],
  expected: Bounds,
  sheet: string,
  vertical: boolean,
): SumCheckTarget[] {
  const axis = vertical ? expected.c1 : expected.r1;
  return actual.filter(
    r => r.sheet === sheet && (vertical ? r.c1 <= axis && axis <= r.c2 : r.r1 <= axis && axis <= r.r2),
  );
}

function checkSumRange(
  actual: readonly SumCheckTarget[],
  raw: string,
  owner: CellKey,
  resolve: (name: string) => string | undefined,
): SumCheckResult {
  const [qualified, address] = split(raw.trim());
  const expected = rect(
    address
      .normalize('NFKC')
      .split(':')
      .map(x => x.trim())
      .join(':'),
  );
  if (!expected || !singleLane(expected)) return { kind: 'invalid' };
  const sheetsInFormula = new Set(actual.map(range => range.sheet));
  if (qualified === null && sheetsInFormula.size !== 1) return { kind: 'ambiguous-sheet' };
  const target = qualified === null ? actual[0]?.sheet : resolve(qualified.trim());
  if (!target) return { kind: 'invalid' };
  const ownerPosition = pt(owner.addr);
  if (owner.sheet === target && ownerPosition && includes(expected, ownerPosition)) return { kind: 'self' };

  let vertical = expected.c1 === expected.c2;
  let matching = vertical ? matchingSumLane(actual, expected, target, true) : [];
  if (!matching.length && expected.r1 === expected.r2) {
    vertical = false;
    matching = matchingSumLane(actual, expected, target, false);
  }
  if (!matching.length) return { kind: 'different-lane' };
  const [from, to] = vertical ? [expected.r1, expected.r2] : [expected.c1, expected.c2];
  const intervals = matching
    .map(range => (vertical ? [range.r1, range.r2] : [range.c1, range.c2]))
    .map(([start, end]) => [Math.max(from, start), Math.min(to, end)])
    .filter(([start, end]) => start <= end)
    .sort(([left], [right]) => left - right);
  const gaps: SumCheckTarget[] = [];
  let count = 0;
  let cursor = from;
  const addGap = (start: number, end: number) => {
    if (start > end) return;
    const left = vertical ? ab(expected.c1) + start : ab(start) + expected.r1;
    const right = vertical ? ab(expected.c1) + end : ab(end) + expected.r1;
    const range = rect(left + ':' + right);
    if (range) gaps.push({ ...range, sheet: target });
    count += end - start + 1;
  };
  for (const [start, end] of intervals) {
    addGap(cursor, start - 1);
    cursor = Math.max(cursor, end + 1);
  }
  addGap(cursor, to);
  return { kind: count ? 'missing' : 'ok', count, gaps };
}

function renderSumTablePicker(
  actual: readonly SumCheckTarget[],
  sheets: ReadonlyMap<string, SheetDto>,
  field: HTMLInputElement,
  clear: () => void,
): void {
  const select = $('sum-table-column') as HTMLSelectElement;
  const choices: HTMLOptionElement[] = [];
  for (const sheet of sheets.values()) {
    for (const table of sheet.tables ?? []) {
      for (const column of table.columns) {
        const expected = column.address ? rect(column.address) : null;
        if (
          !expected ||
          expected.c1 !== expected.c2 ||
          !matchingSumLane(actual, expected, sheet.name, true).some(r => r.r1 <= expected.r2 && expected.r1 <= r.r2)
        )
          continue;
        const choice = el('option', sheet.name + ' › ' + table.name + ' [' + column.name + '] (' + expected.addr + ')');
        choice.value = "'" + sheet.name.replace(/'/g, "''") + "'!" + expected.addr;
        choices.push(choice);
      }
    }
  }
  $('sum-table-picker').hidden = choices.length === 0;
  const placeholder = el('option', '明細の列を選択…');
  placeholder.value = '';
  select.replaceChildren(placeholder, ...choices);
  select.value = choices.some(choice => choice.value === field.value) ? field.value : '';
  select.onchange = () => {
    if (!select.value) return;
    field.value = select.value;
    clear();
  };
}

function renderSumCheck(
  owner: CellKey,
  actual: readonly SumCheckTarget[] | null,
  entered: Map<string, string>,
  sheets: ReadonlyMap<string, SheetDto>,
  resolve: (name: string) => string | undefined,
  jump: (target: SumCheckTarget) => void,
  onCompare: (result: SumCheckResult) => void,
): void {
  const panel = $('sum-check');
  const field = $('sum-expected') as HTMLInputElement;
  const form = $('sum-form') as HTMLFormElement;
  const output = $('sum-result');
  panel.hidden = !actual;
  output.replaceChildren();
  form.onsubmit = null;
  if (!actual) {
    panel.removeAttribute('open');
    return;
  }
  const key = id(owner.sheet, owner.addr);
  if (panel.dataset.cell !== key) {
    panel.dataset.cell = key;
    panel.removeAttribute('open');
  }
  const saved = entered.get(key);
  if (saved !== undefined) panel.setAttribute('open', '');
  field.value = saved ?? '';
  $('sum-actual').textContent = '数式の参照範囲：' + actual.map(range => id(range.sheet, range.addr)).join('、');
  const clear = () => {
    field.removeAttribute('aria-invalid');
    output.replaceChildren();
  };
  field.oninput = () => {
    clear();
    const select = $('sum-table-column') as HTMLSelectElement;
    if (select.value !== field.value) select.value = '';
  };
  renderSumTablePicker(actual, sheets, field, clear);
  const show = (value: string, submitted = false) => {
    const result = checkSumRange(actual, value, owner, resolve);
    if (submitted) onCompare(result);
    field.setAttribute('aria-invalid', String(result.kind !== 'missing' && result.kind !== 'ok'));
    switch (result.kind) {
      case 'invalid':
        output.replaceChildren(el('p', '1列または1行の明細範囲を入力してください。例：E4:E7'));
        return;
      case 'ambiguous-sheet':
        output.replaceChildren(el('p', '複数のシートを参照しています。シート名も指定してください。例：明細!E4:E7'));
        return;
      case 'different-lane':
        output.replaceChildren(el('p', '参照元と同じシートの、参照されている列または行を指定してください。'));
        return;
      case 'self':
        output.replaceChildren(el('p', '明細範囲に集計セル自体は含めないでください。'));
        return;
      case 'ok':
        output.replaceChildren(el('p', '指定した明細範囲に参照漏れはありません。'));
        return;
      case 'missing': {
        const list = el('ul');
        for (const gap of result.gaps) {
          const item = el('li');
          item.append(button(id(gap.sheet, gap.addr), () => jump(gap)));
          list.append(item);
        }
        output.replaceChildren(
          el('p', '指定範囲のうち、SUMに含まれないセル：' + result.count.toLocaleString('ja-JP') + '件'),
          list,
        );
      }
    }
  };
  field.removeAttribute('aria-invalid');
  if (saved !== undefined) show(saved);
  form.onsubmit = event => {
    event.preventDefault();
    entered.set(key, field.value);
    show(field.value, true);
  };
}
