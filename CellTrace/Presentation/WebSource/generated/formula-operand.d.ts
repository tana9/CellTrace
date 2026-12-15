/**
 * This is a TypeGen auto-generated file.
 * Any changes made to this file can be lost when this file is regenerated.
 */

import type { IndirectPart } from './indirect-part';
import type { ExternalCellReference } from './external-cell-reference';

export interface FormulaOperand {
  start: number;
  length: number;
  sheet?: string;
  address?: string;
  literal?: string;
  acceptsText?: boolean;
  linkOnly?: boolean;
  indirect?: IndirectPart[];
  range?: string;
  external?: ExternalCellReference;
}
