/**
 * This is a TypeGen auto-generated file.
 * Any changes made to this file can be lost when this file is regenerated.
 */

import type { LookupArgument } from './lookup-argument';

export interface IfTest {
  op: string;
  values?: LookupArgument[];
  tests?: IfTest[];
}
