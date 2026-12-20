/**
 * Where a morphing text box's glyphs actually paint ink, so the band a text
 * piece is clipped to (`morph-text-pieces`) can follow its own words rather
 * than the line boxes they sit in. A descender, an italic overhang or an
 * accent reaches past its line box; a band cut at the line box slices it off,
 * one cut through the ink of the neighbouring line lets that line show twice.
 *
 * The canvas reports both the ink box of a string (`actualBoundingBox*`) and
 * the font's own ascent and descent (`fontBoundingBox*`), which is what CSS
 * places a line's baseline with.
 *
 * @module render/morph-text-ink
 */
import type { FrameParagraph, MorphTextMeasure } from './morph-text-frame-read.js';
import type { MorphTextRect } from './morph-text-spans.js';
/** A string's ink and its font's ascent and descent, in px about its baseline origin. */
export interface MorphTextInkBox {
    /** Ink extent left of the origin (positive reaches left) and right of it. */
    left: number;
    right: number;
    /** Ink above and below the baseline. */
    ascent: number;
    descent: number;
    /** The font's ascent and descent, which place the baseline in its line. */
    fontAscent: number;
    fontDescent: number;
}
/** Ink of `text` painted in the canvas `font`, or `undefined` when nothing can measure. */
export type MorphTextInkMeasure = (text: string, font: string, kerning: boolean) => MorphTextInkBox | undefined;
/** The default ink measurer: a 2D canvas, the one the advance widths come from. */
export declare const measureMorphTextInkWithCanvas: MorphTextInkMeasure;
/**
 * The baseline (px from the line's top) of a line of `paragraph` whose runs
 * are `touched`, `height` tall. CSS centres each inline box's line height on
 * its own ascent and descent; the strut is the paragraph's own font at its own
 * size, and under exact spacing (runs at `line-height: 0`) it alone counts.
 */
export declare function lineBaseline(paragraph: FrameParagraph, touched: number[], sizeOf: (index: number) => number, height: number, ink: MorphTextInkMeasure): number | undefined;
/** Where each glyph of `[start, end)`, advancing from `x` on `baseline`, paints ink. */
export declare function glyphInk(paragraph: FrameParagraph, start: number, end: number, x: number, baseline: number, measure: MorphTextMeasure, ink: MorphTextInkMeasure): MorphTextRect[] | undefined;
/** The smallest rectangle holding every one of `rects`, or `undefined` for none. */
export declare function union(rects: MorphTextRect[]): MorphTextRect | undefined;
//# sourceMappingURL=morph-text-ink.d.ts.map