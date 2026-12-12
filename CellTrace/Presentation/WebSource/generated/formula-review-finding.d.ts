/**
 * This is a TypeGen auto-generated file.
 * Any changes made to this file can be lost when this file is regenerated.
 */

import type { FormulaReviewKind } from './formula-review-kind';

export interface FormulaReviewFinding {
  address: string;
  kind: FormulaReviewKind;
  expectedFormula: string;
  above: string;
  below: string;
  cells?: string[];
}
