/**
 * Where each glyph of a one-line text box sits, so a pair that turns while its
 * type changes can be carried glyph by glyph (see `morph-text-glyph-plan`).
 *
 * @module render/morph-text-glyphs
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { MorphTextMeasure } from './morph-text-frame-read.js';
import type { MorphTextInkMeasure } from './morph-text-ink.js';
/** One glyph's advance cell, in px from the element's own left edge. */
export interface MorphGlyphCell {
    /** Index of the glyph in the paragraph's text. */
    index: number;
    x0: number;
    x1: number;
    /** The middle of the glyph's ink (its advance cell and line box where nothing measures ink). */
    cx: number;
    cy: number;
}
/** Most glyphs a pair may be split into before it keeps its whole-box turn. */
export declare const MAX_MORPH_GLYPHS = 48;
/**
 * The advance cells of the visible glyphs of `element`, or `undefined` when it
 * is not one paragraph on one line of plain text.
 */
export declare function morphTextGlyphCells(element: PptxElement, measure: MorphTextMeasure, ink?: MorphTextInkMeasure): MorphGlyphCell[] | undefined;
//# sourceMappingURL=morph-text-glyphs.d.ts.map