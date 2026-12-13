/**
 * This is a TypeGen auto-generated file.
 * Any changes made to this file can be lost when this file is regenerated.
 */

import type { IfPart } from './if-part';
import type { IfTest } from './if-test';
import type { FormulaReference } from './formula-reference';
import type { LookupArgument } from './lookup-argument';

export interface IfAnalysis {
  start: number;
  length: number;
  condition: IfPart;
  whenTrue: IfPart;
  whenFalse: IfPart;
  test?: IfTest;
  outside?: FormulaReference[];
  whole: boolean;
  parent?: number;
  inTrueBranch?: boolean;
  trueValue?: LookupArgument;
  falseValue?: LookupArgument;
}
