/**
 * This is a TypeGen auto-generated file.
 * Any changes made to this file can be lost when this file is regenerated.
 */

import type { TableColumnSnapshot } from './table-column-snapshot';

export interface TableSnapshot {
  name: string;
  columns: TableColumnSnapshot[];
  firstRow: number;
  lastRow: number;
  firstColumn: number;
  hasHeader: boolean;
  hasTotals: boolean;
}
