'use strict';

interface WorkbookTransferHeader {
  readonly workbook: WorkbookDto;
  readonly cellCounts: readonly number[];
}
interface WorkbookTransferState {
  readonly revision: number;
  readonly header: WorkbookTransferHeader;
  readonly cells: CellDto[][];
}
let pendingWorkbookTransfer: WorkbookTransferState | null = null;

function beginWorkbookTransfer(header: WorkbookTransferHeader, revision: number): boolean {
  const sheets = header.workbook.sheets;
  if (
    !Number.isSafeInteger(revision) ||
    revision <= book.revision ||
    !sheets.length ||
    header.cellCounts.length !== sheets.length ||
    sheets.some(
      (sheet, i) => sheet.cells.length || !Number.isSafeInteger(header.cellCounts[i]) || header.cellCounts[i] < 0,
    )
  )
    return false;

  pendingWorkbookTransfer = { revision, header, cells: sheets.map(() => []) };
  return true;
}

function appendWorkbookCells(revision: number, sheetIndex: number, offset: number, cells: readonly CellDto[]): boolean {
  const transfer = pendingWorkbookTransfer;
  if (!transfer || transfer.revision !== revision || !Number.isSafeInteger(sheetIndex)) return false;
  const target = transfer.cells[sheetIndex];
  if (
    !target ||
    offset !== target.length ||
    !cells.length ||
    offset + cells.length > transfer.header.cellCounts[sheetIndex]
  )
    return false;
  for (const cell of cells) target.push(cell);
  return true;
}

// keepPosition: the same file was read again, so stay on the sheet and cell the user was looking at.
function finishWorkbookTransfer(revision: number, keepPosition = false): boolean {
  const transfer = pendingWorkbookTransfer;
  if (
    !transfer ||
    transfer.revision !== revision ||
    transfer.cells.some((cells, i) => cells.length !== transfer.header.cellCounts[i])
  )
    return false;

  const { workbook } = transfer.header;
  pendingWorkbookTransfer = null;
  // Keep the previous sheet usable until every chunk of its replacement arrives.
  return loadWorkbook(
    { ...workbook, sheets: workbook.sheets.map((sheet, i) => ({ ...sheet, cells: transfer.cells[i] })) },
    revision,
    undefined,
    keepPosition,
  );
}

function cancelWorkbookTransfer(revision: number): void {
  if (pendingWorkbookTransfer?.revision === revision) pendingWorkbookTransfer = null;
}
