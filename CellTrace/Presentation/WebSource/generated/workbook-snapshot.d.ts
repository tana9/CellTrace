/**
 * This is a TypeGen auto-generated file.
 * Any changes made to this file can be lost when this file is regenerated.
 */

import type { SheetSnapshot } from './sheet-snapshot';
import type { NameSnapshot } from './name-snapshot';
import type { ExternalBookSnapshot } from './external-book-snapshot';

export interface WorkbookSnapshot {
  fileName: string;
  sheets: SheetSnapshot[];
  names: NameSnapshot[];
  defaultFontName: string;
  defaultFontSize: number;
  manualCalculation: boolean;
  externalBooks?: ExternalBookSnapshot[];
}
