/**
 * This is a TypeGen auto-generated file.
 * Any changes made to this file can be lost when this file is regenerated.
 */

import type { FormulaReference } from './formula-reference';
import type { FormulaOperand } from './formula-operand';
import type { IfAnalysis } from './if-analysis';
import type { LookupCall } from './lookup-call';
import type { ExternalCellReference } from './external-cell-reference';

export interface FormulaAnalysis {
  refs: FormulaReference[];
  warnings: string[];
  operands?: FormulaOperand[];
  hasStaticSumRanges: boolean;
  unresolvedReferences?: string[];
  ifs?: IfAnalysis[];
  lookups?: LookupCall[];
  externals?: ExternalCellReference[];
  refsOutsideIfs?: FormulaReference[];
  externalBooks?: number[];
}
