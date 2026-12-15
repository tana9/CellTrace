'use strict';
// The input cells a result finally comes from: the cells without formulas at the ends of its reference tree.

interface TraceInputs {
  /** Cells without a formula that the result reaches, blank ones included when referred to by themselves. */
  cells: CellKey[];
  /** Named constants the result reaches, by name. */
  constants: Map<string, string>;
  /** Formulas on the way whose references could not all be found, so inputs behind them are missing. */
  unknown: number;
  /** Formulas on the way that use other workbooks' cells, which are not listed. */
  external: number;
  /** The walk stopped at its limit, so the list is not complete. */
  truncated: boolean;
}
const traceInputLimit = 50_000;

/** Every input the cell's formulas reach through their sources, each once, in the workbook's order. */
function traceInputs(root: CellKey): TraceInputs {
  const found = new Map<CellId, CellKey>();
  const constants = new Map<string, string>();
  const seen = new Set<CellId>();
  const stack: CellKey[] = [root];
  let unknown = 0,
    external = 0,
    truncated = false;
  while (stack.length) {
    const key = stack.pop()!;
    const id = cellId(key.sheet, key.addr);
    if (seen.has(id)) continue;
    if (seen.size >= traceInputLimit) {
      truncated = true;
      break;
    }
    seen.add(id);
    const formula = book.index.get(id);
    if (!formula) {
      if (key !== root) found.set(id, key);
      continue;
    }
    if (hasUnknownReferences(formula.unresolvedReferences)) unknown++;
    if (formula.externals?.length) external++;
    for (const ref of formula.refs) {
      if (ref.literal != null) {
        constants.set(ref.alias, ref.literal);
        continue;
      }
      if (ref.r1 === ref.r2 && ref.c1 === ref.c2) {
        stack.push(state(ref.sheet, a1(ref.r1, ref.c1)));
        continue;
      }
      // A range adds its cells with values or formulas; its empty cells add nothing to a total.
      const sheet = book.sheets.get(norm(ref.sheet));
      for (const item of rangeValueCells(sheet, ref)) stack.push(state(sheet!.name, item.address));
    }
  }
  const sheetOrder = [...book.sheets.values()].map(sheet => sheet.name);
  const cells = [...found.values()].sort((a, b) => {
    const pa = pt(a.addr)!,
      pb = pt(b.addr)!;
    return sheetOrder.indexOf(a.sheet) - sheetOrder.indexOf(b.sheet) || pa.r - pb.r || pa.c - pb.c;
  });
  return { cells, constants, unknown, external, truncated };
}

const traceInputsShown = 200;
/** The list under the reference tree, worked out only while it is open. */
function renderTraceInputs(root: CellKey | null) {
  const details = $('trace-inputs') as HTMLDetailsElement;
  const body = $('trace-inputs-body');
  const item = root ? cell(root.sheet, root.addr) : undefined;
  details.hidden = !root || !item?.formula || nav.mode === 'impact';
  if (details.hidden || !details.open || !root) {
    body.replaceChildren();
    $('trace-inputs-count').textContent = '';
    return;
  }
  const inputs = traceInputs(root);
  const total = inputs.cells.length + inputs.constants.size;
  $('trace-inputs-count').textContent = `（${total.toLocaleString('ja-JP')}件${inputs.truncated ? '以上' : ''}）`;
  const rows = inputs.cells.slice(0, traceInputsShown).map(key => {
    const tr = el('tr'),
      td = el('td');
    td.append(button(cellName(key.sheet, key.addr), () => go(key, { focusGrid: true })));
    tr.append(td, el('td', display(cell(key.sheet, key.addr))));
    return tr;
  });
  for (const [name, value] of inputs.constants) {
    const tr = el('tr');
    tr.append(el('td', name + '（名前付き定数）'), el('td', value));
    rows.push(tr);
  }
  const table = el('table');
  table.className = 'links';
  const tbody = el('tbody');
  tbody.append(...rows);
  table.append(tbody);
  const notes: string[] = [];
  if (!total) notes.push('たどり着く入力セルはありません');
  if (inputs.cells.length > traceInputsShown)
    notes.push(`先頭の${traceInputsShown}件を表示しています（全${inputs.cells.length.toLocaleString('ja-JP')}件）`);
  if (inputs.truncated) notes.push('セルが多いため途中までたどりました');
  if (inputs.unknown)
    notes.push(`参照先を特定できない数式が${inputs.unknown.toLocaleString('ja-JP')}件あり、その先の入力は含みません`);
  if (inputs.external)
    notes.push(
      `外部ブックを参照する数式が${inputs.external.toLocaleString('ja-JP')}件あり、外部ブックのセルは含みません`,
    );
  const note = el('p', notes.join(' ／ '));
  note.className = 'notice';
  body.replaceChildren(table, ...(notes.length ? [note] : []));
}
$('trace-inputs').addEventListener('toggle', () => renderTraceInputs(inspectedCell()));
