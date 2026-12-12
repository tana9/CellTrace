/**
 * This is a TypeGen auto-generated file.
 * Any changes made to this file can be lost when this file is regenerated.
 */

import type { CellBorderSnapshot } from './cell-border-snapshot';
import type { CellBarSnapshot } from './cell-bar-snapshot';

export interface CellStyleSnapshot {
  fill?: string;
  fontColor?: string;
  bold?: boolean;
  italic?: boolean;
  underline?: boolean;
  strikethrough?: boolean;
  fontScale?: number;
  top?: CellBorderSnapshot;
  right?: CellBorderSnapshot;
  bottom?: CellBorderSnapshot;
  left?: CellBorderSnapshot;
  bar?: CellBarSnapshot;
  diagonalUp?: CellBorderSnapshot;
  diagonalDown?: CellBorderSnapshot;
  fontName?: string;
}
