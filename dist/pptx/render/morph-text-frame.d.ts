/**
 * Where a morphing text box's TEXT sits, so a matched pair can carry its
 * glyphs rather than its box.
 *
 * A matched pair normally interpolates its whole box: the incoming half starts
 * scaled onto the outgoing box and the ghost ends scaled onto the incoming one.
 * For a shape that is the morph PowerPoint plays. For a text box it is not,
 * because PowerPoint morphs the text's own line fragments, not the container.
 * Measured on PowerPoint 16's render (`CreateVideo`, 60 fps, 960 x 540):
 *
 *   - Calibri -> Courier New, same box, 32 pt: the line's right edge travels
 *     565 -> 776 px on the morph curve while its left edge stays at 49-50 px,
 *     and BOTH renders are stretched onto that interpolated line: mid-morph the
 *     Calibri word "Lorem" is visibly widened and the Courier one narrowed, and
 *     where the two faces place a letter differently (monospace against
 *     proportional) the two copies show through each other.
 *   - Calibri 24 -> 48 pt, same box: one sharp copy that scales uniformly about
 *     the line's start, 209 -> 419 px wide and 19 -> 40 px tall.
 *   - Calibri Light -> Calibri (issue #141, synthetic and the corporate deck's
 *     slides 6 -> 7): the two faces have nearly proportional advances, so the
 *     stretched renders coincide and read as one copy whose weight thickens.
 *   - A wrapped paragraph whose line breaks differ (28 -> 36 pt in a 500 pt
 *     box) splits into the pieces that share a line in BOTH layouts
 *     ("consectetur" leaves the end of line 1 for the start of line 2), and
 *     each piece flies on its own.
 *   - A box that TURNS (0 -> 40 or 60 degrees, Calibri -> Arial or 32 -> 40
 *     pt) carries one glyph-aligned copy too, turning about the middle of its
 *     text (see `morph-text-transform`).
 *   - A box flipped horizontally paints its text unmirrored, and a flip that
 *     changes between the slides leaves the text alone: it travels and
 *     restyles exactly like an unflipped one, never mirroring through zero.
 *   - A box flipped vertically paints its text upside down, and gaining or
 *     losing that flip turns the text half way round about its middle
 *     (see `morph-text-flip`).
 *
 * The overlay can only move a whole element, so this resolves the case where
 * every paragraph is ONE line in both layouts (or the two layouts are the same
 * text in the same fonts in an equally wide column, which breaks identically):
 * then each half maps onto the other by one scale about the text's alignment
 * anchor, and the result is exact for one paragraph and close for several.
 * Wrapped text whose breaks may differ is split into its pieces instead (see
 * `morph-text-pieces`), or left to the box interpolation when it cannot be.
 *
 * @module render/morph-text-frame
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { MorphFontMetrics } from './morph-text-baseline.js';
import type { MorphTextMeasure, ReadFrameOptions } from './morph-text-frame-read.js';
import type { MorphTextInkMeasure } from './morph-text-ink.js';
import type { MorphTextAlignment } from './morph-text-transform.js';
export type { MorphTextMeasure } from './morph-text-frame-read.js';
export { measureMorphTextWithCanvas } from './morph-text-frame-read.js';
export type { MorphTextAlignment, MorphTextTransform } from './morph-text-transform.js';
export { morphTextGhostEnd, morphTextGhostStart, morphTextIncomingEnd, morphTextIncomingStart, morphTextTail, } from './morph-text-transform.js';
/**
 * Resolve how a matched text pair's outgoing text maps onto its incoming text,
 * or `undefined` when the pair has to keep interpolating its box.
 *
 * @param from - The outgoing half.
 * @param to - The incoming half.
 * @param measure - Text measurement; defaults to a canvas. Without one only a
 *   pair in identical fonts and an equally wide column can be aligned.
 */
export declare function resolveMorphTextAlignment(fromHalf: PptxElement, toHalf: PptxElement, measure?: MorphTextMeasure, options?: Pick<ReadFrameOptions, 'withBody'> & {
    metrics?: MorphFontMetrics;
    ink?: MorphTextInkMeasure;
}): MorphTextAlignment | undefined;
//# sourceMappingURL=morph-text-frame.d.ts.map