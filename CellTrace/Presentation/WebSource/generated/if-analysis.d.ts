/**
 * This is a TypeGen auto-generated file.
 * Any changes made to this file can be lost when this file is regenerated.
 */

import type { IfPart } from './if-part';
import type { IfTest } from './if-test';

export interface IfAnalysis {
  start: number;
  length: number;
  condition: IfPart;
  whenTrue: IfPart;
  whenFalse: IfPart;
  test?: IfTest;
}
