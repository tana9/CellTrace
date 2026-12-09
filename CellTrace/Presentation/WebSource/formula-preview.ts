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
    const raw =
      operand.literal != null ? numberLiteral(operand.literal) : previewLiteral(source, operand.acceptsText === true);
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

const previewTextLength = 40;

function numberLiteral(text: string): string | null {
  return /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i.test(text) ? text : null;
}

/**
 * The saved value written as an Excel literal: numbers anywhere, text ("済") and TRUE/FALSE only where the
 * analyzer marked the operand as compared, joined or chosen by IF. Long text is shortened for display.
 */
function previewLiteral(source: CellDto | null | undefined, acceptsText: boolean): string | null {
  if (!source || source.value == null) return null;
  if (source.valueType === 'Number') return numberLiteral(source.value);
  if (!acceptsText) return null;
  if (source.valueType === 'Boolean')
    return /^true$/i.test(source.value) ? 'TRUE' : /^false$/i.test(source.value) ? 'FALSE' : null;
  if (source.valueType !== 'Text') return null;
  const text = source.value.length > previewTextLength ? source.value.slice(0, previewTextLength) + '…' : source.value;
  return '"' + text.replaceAll('"', '""') + '"';
}
