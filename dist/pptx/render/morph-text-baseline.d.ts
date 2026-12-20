/**
 * Where a carried text's first BASELINE sits and how tall its capitals are,
 * so two restyled halves can be laid baseline on baseline and cap on cap.
 *
 * PowerPoint 16 (`CreateVideo`, 720p) on a 36 pt line changing Calibri ->
 * Arial: the "L" of "Lorem" is ONE stem whose height runs 30 -> 33 -> 33 ->
 * 34 -> 35 px through the morph, its foot on one baseline; the two faces only
 * double where their advances differ, along the line. Laid line top on line
 * top at one vertical scale, ours painted two stems, 30 and 35 px tall. The
 * same holds for the change in a box standing at 20 degrees.
 *
 * Two faces can also put their baselines at different depths in a line box
 * (CSS centres each face's ascent + descent in the line height), so the
 * anchor moves to the first baseline before anything is scaled about it.
 *
 * @module render/morph-text-baseline
 */
import type { TextFrame } from './morph-text-frame-read.js';
/**
 * A face's ascent, descent and (when known) capital height, in px, for a canvas
 * `font` shorthand.
 */
export type MorphFontMetrics = (font: string) => {
    ascent: number;
    descent: number;
    capHeight?: number;
} | undefined;
/**
 * The default metrics: the font bounding box a 2D canvas reports, which CSS
 * lays lines out with, and the height of a capital "H". Measured at
 * {@link REFERENCE_PX} and scaled down, so whole-px rounding cannot skew a
 * small size (two sizes of one face then compare at exactly their ratio).
 */
export declare const measureMorphFontWithCanvas: MorphFontMetrics;
/**
 * How far below the frame's anchor its first baseline sits, in px, or
 * `undefined` when it cannot be worked out (a `line-height` of `normal`, a
 * space before a paragraph of a block not anchored at its top, no metrics).
 * Every paragraph is taken to be one line, as the carried-text mapping needs.
 */
export declare function morphTextFirstBaseline(frame: TextFrame, metrics: MorphFontMetrics): number | undefined;
/**
 * The capital height (px) a one-line, one-face frame paints, or `undefined`
 * when the frame has several lines or faces, or no metrics say.
 */
export declare function morphTextCapHeight(frame: TextFrame, metrics: MorphFontMetrics): number | undefined;
//# sourceMappingURL=morph-text-baseline.d.ts.map