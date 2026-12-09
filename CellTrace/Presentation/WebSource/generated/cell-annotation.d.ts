/**
 * This is a TypeGen auto-generated file.
 * Any changes made to this file can be lost when this file is regenerated.
 */

import type { AnnotationKind } from './annotation-kind';

export interface CellAnnotation {
  kind: AnnotationKind;
  author?: string;
  text: string;
  isReply: boolean;
}
