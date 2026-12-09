'use strict';
// Copying the selected cell's address, shown value or formula to the clipboard.

type CopyKind = 'address' | 'value' | 'formula';

/** A reference Excel accepts when pasted into a formula: 'Sheet 1'!B3, 集計!B3. */
function excelReference(sheet: string, addr: string) {
  const plain = /^[\p{L}_][\p{L}\p{N}_.]*$/u.test(sheet) && !/^[A-Za-z]{1,3}\d+$/.test(sheet);
  return (plain ? sheet : "'" + sheet.replaceAll("'", "''") + "'") + '!' + addr;
}

/** The text copied for each kind. Blank and unsaved results copy as empty text, not as their labels. */
function cellCopyText(kind: CopyKind, sheet: string, addr: string, c: CellDto | undefined): string | null {
  switch (kind) {
    case 'address':
      return excelReference(sheet, addr);
    case 'formula':
      return c?.formula ?? null;
    case 'value':
      return !c || c.valueState === 'missingCache' ? '' : (c.formattedValue ?? c.value ?? '');
  }
}

async function copyText(text: string): Promise<boolean> {
  try {
    await navigator.clipboard.writeText(text);
    return true;
  } catch {
    // Older hosts or a report opened from a file may refuse the async clipboard; fall back to a selection copy.
    const area = document.createElement('textarea');
    area.value = text;
    area.setAttribute('readonly', '');
    area.style.position = 'fixed';
    area.style.opacity = '0';
    document.body.append(area);
    area.select();
    const copied = document.execCommand('copy');
    area.remove();
    return copied;
  }
}

const copyLabels: Record<CopyKind, string> = { address: '番地', value: '値', formula: '数式' };

type CopySource = () => (CellKey & { cell: CellDto | undefined }) | null;
let cellCopySource: { current: CopySource; report: (message: string) => void } | null = null;

/** Copies part of the selected cell and reports the result in the status line. */
async function copySelectedCell(kind: CopyKind) {
  if (!cellCopySource) return;
  const { current, report } = cellCopySource;
  const selected = current();
  if (!selected) return;
  const text = cellCopyText(kind, selected.sheet, selected.addr, selected.cell);
  if (text === null) return;
  const label = copyLabels[kind];
  report(
    (await copyText(text))
      ? `${label}をコピーしました：${text.length > 60 ? text.slice(0, 60) + '…' : text || '（空）'}`
      : `${label}をコピーできませんでした。`,
  );
}

function installCellCopy(current: CopySource, report: (message: string) => void) {
  cellCopySource = { current, report };
  for (const kind of Object.keys(copyLabels) as CopyKind[])
    document.getElementById('copy-' + kind)?.addEventListener('click', () => void copySelectedCell(kind));
}

/** Ctrl+C on the sheet copies the shown value, as in Excel. */
function isCopyShortcut(e: KeyboardEvent) {
  return (e.key === 'c' || e.key === 'C') && e.ctrlKey && !e.altKey && !e.metaKey && !e.shiftKey;
}

function renderCopyButtons(c: CellDto | undefined) {
  const formula = document.getElementById('copy-formula') as HTMLButtonElement | null;
  if (formula) formula.disabled = !c?.formula;
}
