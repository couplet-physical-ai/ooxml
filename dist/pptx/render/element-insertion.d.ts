import type { PptxElement } from 'ooxml-core/pptx';
import type { ViewerMode } from '../types.js';
export interface ElementInsertionTarget {
    canEdit: boolean;
    mode: ViewerMode;
    hasActiveSlide: boolean;
    editTemplateMode: boolean;
}
/** Prepare a caller-owned model for insertion into an ordinary editable slide. */
export declare function prepareElementForInsertion(element: PptxElement, target: ElementInsertionTarget): PptxElement | undefined;
//# sourceMappingURL=element-insertion.d.ts.map