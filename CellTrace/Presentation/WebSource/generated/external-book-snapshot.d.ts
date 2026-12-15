/**
 * This is a TypeGen auto-generated file.
 * Any changes made to this file can be lost when this file is regenerated.
 */

import type { ExternalSheetSnapshot } from './external-sheet-snapshot';

export interface ExternalBookSnapshot {
  number: number;
  name: string;
  folder?: string;
  sheets: ExternalSheetSnapshot[];
}
