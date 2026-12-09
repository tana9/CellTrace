'use strict';

interface FormulaValuePart {
  text: string;
  sheet?: string | null;
  address?: string | null;
}

function formulaValueParts(
  formula: string,
  operands: FormulaAnalysisDto['operands'],
  lookup: (sheet: string, address: string) => CellDto | undefined,
): FormulaValuePart[] {
  if (!operands?.length) return [{ text: formula }];
  const parts: FormulaValuePart[] = [];
  let cursor = 0;
  for (const operand of [...operands].sort((a, b) => a.start - b.start)) {
    const end = operand.start + operand.length;
    if (operand.start < cursor || operand.length <= 0 || end > formula.length) continue;
    const original = formula.slice(operand.start, end);
    const source = operand.sheet && operand.address ? lookup(operand.sheet, operand.address) : null;
    let raw = operand.literal ?? (source?.valueType === 'Number' ? (source.value ?? null) : null);
    if (raw !== null && !/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i.test(raw)) raw = null;
    parts.push({ text: formula.slice(cursor, operand.start) });
    if (source?.valueState === 'missingCache') parts.push({ text: '〔未取得〕' });
    else if (raw === null) parts.push({ text: original });
    else {
      const signed = /^[+-]/.test(raw);
      if (signed) parts.push({ text: '(' });
      parts.push({ text: raw, sheet: source ? operand.sheet : null, address: source ? operand.address : null });
      if (signed) parts.push({ text: ')' });
    }
    cursor = end;
  }
  parts.push({ text: formula.slice(cursor) });
  return parts.filter(part => part.text);
}
