/**
 * This is a TypeGen auto-generated file.
 * Any changes made to this file can be lost when this file is regenerated.
 */

import type { WorkbookSnapshot } from './workbook-snapshot';
import type { ReportStartCell } from './report-start-cell';

export interface InteractiveReportPayload {
  workbook: WorkbookSnapshot;
  includeReview: boolean;
  startCell?: ReportStartCell;
}
