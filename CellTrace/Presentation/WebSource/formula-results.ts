'use strict';
// The check results: saved errors, missing results and unresolved references among the workbook's formulas.
type FormulaResultKind = 'error' | 'missing' | 'unresolved';
type CheckKind = FormulaResultKind | 'pattern';
interface FormulaResultEntry extends CellKey {
  reason: string;
}
type FormulaResultFindings = Record<FormulaResultKind, FormulaResultEntry[]>;

function collectFormulaResults(sheets: Iterable<SheetDto>): FormulaResultFindings {
  const found: FormulaResultFindings = { error: [], missing: [], unresolved: [] };
  for (const sheet of sheets) {
    for (const cell of sheet.cells) {
      if (!cell.formula) continue;
      const location = { sheet: sheet.name, addr: cell.address };
      if (cell.valueState === 'cached' && cell.valueType === 'Error')
        found.error.push({ ...location, reason: cell.value ?? 'エラー' });
      else if (cell.valueState === 'missingCache')
        found.missing.push({ ...location, reason: '保存結果を取得できません' });
      const unresolved =
        book.index.get(cellId(sheet.name, cell.address))?.unresolvedReferences ?? cell.analysis?.unresolvedReferences;
      if (unresolved?.length) found.unresolved.push({ ...location, reason: unresolved.join(' ／ ') });
    }
  }
  for (const kind of ['error', 'missing', 'unresolved'] as const)
    found[kind].sort((a, b) => addressOrder(a.addr) - addressOrder(b.addr));
  return found;
}

function addressOrder(address: string): number {
  const point = pt(address);
  return point ? (point.r - 1) * 16384 + point.c : Number.MAX_SAFE_INTEGER;
}
