import type { EnvelopeFontSpec } from './text-warp-envelope-types.js';
/** The font size (px) `font` renders at, defaulting like every other text path. */
export declare function envelopeFontSizePx(font: EnvelopeFontSpec): number;
/** The CSS `font` shorthand for `font`, shared by measurement and glyph tracing. */
export declare function toCanvasFont(font: EnvelopeFontSpec, sizePx?: number): string;
/**
 * Per-character advance widths for `text` set in `font`, measured in the
 * context of the whole prefix (shaped scripts and kerning need it) so that
 * each glyph's start (the sum of the advances before it) is kerned.
 *
 * Falls back to a flat `0.55em`-per-character estimate when there is no DOM
 * to measure with (SSR, or a test environment without a 2D canvas context).
 */
export declare function measureGlyphAdvances(text: string, font: EnvelopeFontSpec): number[];
/**
 * The advance width of `text` in `font` (kerned, like the per-glyph advances
 * above), or `undefined` when there is no canvas to measure with.
 */
export declare function measureTextAdvance(text: string, font: EnvelopeFontSpec): number | undefined;
/** A glyph's ink extent relative to its own origin (baseline, left advance edge). */
export interface GlyphInkExtent {
    left: number;
    right: number;
    /** Distance above the baseline (positive = up). */
    ascent: number;
    /** Distance below the baseline (positive = down). */
    descent: number;
}
/**
 * The ink extent of one `char` in `font` via `measureText`'s
 * `actualBoundingBox*` metrics, used for a glyph with no outline. Returns
 * `undefined` without a canvas or when the environment reports no ink metrics;
 * the caller then estimates the box from the advance and font size.
 */
export declare function measureGlyphInk(char: string, font: EnvelopeFontSpec): GlyphInkExtent | undefined;
/** Test hook: forget the cached measurement context. */
export declare function resetGlyphEnvelopeMeasureCache(): void;
//# sourceMappingURL=text-warp-envelope-measure.d.ts.map