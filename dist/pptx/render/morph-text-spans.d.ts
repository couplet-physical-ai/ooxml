/**
 * The text of a morphing paragraph, run by run: which runs a stretch of it
 * spans and how far it advances, measured the way the browser lays it out.
 * Shared by the word layout (`morph-text-lines`) and its ink (`morph-text-ink`).
 *
 * @module render/morph-text-spans
 */
import type { FrameParagraph, MorphTextMeasure } from './morph-text-frame-read.js';
/** A rectangle in px from an element's own top-left corner. */
export interface MorphTextRect {
    left: number;
    top: number;
    right: number;
    bottom: number;
}
export declare function pxOf(value: string | number | undefined): number | undefined;
/** The runs of `paragraph` that `[start, end)` touches, with the slice of each. */
export declare function slices(paragraph: FrameParagraph, start: number, end: number): {
    index: number;
    text: string;
    from: number;
}[];
/** Advance width of `paragraph.text.slice(start, end)`, measured run by run. */
export declare function spanWidth(paragraph: FrameParagraph, start: number, end: number, measure: MorphTextMeasure): number | undefined;
/** The font family of a canvas `font` shorthand. */
export declare const familyOf: (font: string) => string;
//# sourceMappingURL=morph-text-spans.d.ts.map