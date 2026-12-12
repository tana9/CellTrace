/**
 * This is a TypeGen auto-generated file.
 * Any changes made to this file can be lost when this file is regenerated.
 */

import type { CellValueType } from './cell-value-type';
import type { CellValueState } from './cell-value-state';
import type { FormulaAnalysis } from './formula-analysis';
import type { CellAnnotation } from './cell-annotation';

export interface CellSnapshot {
  address: string;
  formula?: string;
  value?: string;
  valueType: CellValueType;
  valueState: CellValueState;
  numberFormat: string;
  numberFormatId: number;
  formattedValue?: string;
  analysis?: FormulaAnalysis;
  annotations?: CellAnnotation[];
  formulaShape?: number;
  style?: number;
}
