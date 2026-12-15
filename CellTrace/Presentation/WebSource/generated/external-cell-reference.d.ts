/**
 * This is a TypeGen auto-generated file.
 * Any changes made to this file can be lost when this file is regenerated.
 */

import type { CellValueType } from './cell-value-type';

export interface ExternalCellReference {
  book: string;
  sheet: string;
  address: string;
  number: number;
  r1: number;
  r2: number;
  c1: number;
  c2: number;
  value?: string;
  valueType?: CellValueType;
  alias?: string;
}
