import type { DocxInk } from 'ooxml-core/docx';
import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { locateFloat, nextFloatHeight } from './print-float-locate.js';
export interface DrawHelpers {
    locateFloat: typeof locateFloat;
    nextFloatHeight: typeof nextFloatHeight;
}
export declare function setDrawHelpers(value: DrawHelpers): void;
/** The helpers; the Draw tab's code runs only after `draw-loader.ts` has set them. */
export declare function drawHelpers(): DrawHelpers & {
    inkOf(node: ProseMirrorNode): DocxInk | undefined;
};
