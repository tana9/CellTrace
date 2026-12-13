/**
 * This is a TypeGen auto-generated file.
 * Any changes made to this file can be lost when this file is regenerated.
 */

import type { CellSnapshot } from './cell-snapshot';
import type { FormulaReviewFinding } from './formula-review-finding';
import type { TableSnapshot } from './table-snapshot';
import type { ColumnWidthSnapshot } from './column-width-snapshot';
import type { CellStyleSnapshot } from './cell-style-snapshot';
import type { RowHeightSnapshot } from './row-height-snapshot';
import type { StyleRunSnapshot } from './style-run-snapshot';

export interface SheetSnapshot {
  name: string;
  cells: CellSnapshot[];
  mergedRanges: string[];
  reviewFindings?: FormulaReviewFinding[];
  isHidden: boolean;
  tables?: TableSnapshot[];
  defaultColumnWidth: number;
  defaultColumnWidthIsOpenXml: boolean;
  columnWidths?: ColumnWidthSnapshot[];
  cellStyles?: CellStyleSnapshot[];
  defaultRowHeight: number;
  rowHeights?: RowHeightSnapshot[];
  rowStyles?: StyleRunSnapshot[];
  columnStyles?: StyleRunSnapshot[];
  blankCellsOmitted: boolean;
  frozenRows: number;
  frozenColumns: number;
}
