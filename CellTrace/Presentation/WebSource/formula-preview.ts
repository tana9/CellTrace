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
    // Every cell operand links to its cell, also when its value is not shown (blank, unsaved, text in SUM),
    // so the cause of an error or a missing result can be followed from here.
    const link = operand.sheet && operand.address ? { sheet: operand.sheet, address: operand.address } : {};
    parts.push({ text: formula.slice(cursor, operand.start) });
    if (operand.linkOnly) parts.push({ text: original, ...link });
    else if (source?.valueState === 'missingCache') parts.push({ text: '〔未取得〕', ...link });
    else if (raw === null) parts.push({ text: original, ...link });
    else {
      const signed = /^[+-]/.test(raw);
      if (signed) parts.push({ text: '(' });
      parts.push({ text: raw, ...link });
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
 * The saved value written as an Excel literal: numbers and errors anywhere, text ("済") and TRUE/FALSE only where the
 * analyzer marked the operand as compared, joined or chosen by IF. Long text is shortened for display.
 */
function previewLiteral(source: CellDto | null | undefined, acceptsText: boolean): string | null {
  if (!source || source.value == null) return null;
  if (source.valueType === 'Number') return numberLiteral(source.value);
  // An error passes through any calculation, so it is shown wherever it is used: #DIV/0!, #N/A, ...
  if (source.valueType === 'Error') return /^#[A-Z0-9/!?_]+$/i.test(source.value) ? source.value : null;
  if (!acceptsText) return null;
  if (source.valueType === 'Boolean')
    return /^true$/i.test(source.value) ? 'TRUE' : /^false$/i.test(source.value) ? 'FALSE' : null;
  if (source.valueType !== 'Text') return null;
  const text = source.value.length > previewTextLength ? source.value.slice(0, previewTextLength) + '…' : source.value;
  return '"' + text.replaceAll('"', '""') + '"';
}
