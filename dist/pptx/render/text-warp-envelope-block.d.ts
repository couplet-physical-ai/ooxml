/**
 * Unwarped layout of a WordArt envelope text block, the input to the
 * envelope mapping (`text-warp-envelope-map.ts`). Measured against
 * PowerPoint COM renders (2026-09-24, see `docs/guide/visual-effects.md`):
 *
 *  - Paragraphs stack as ordinary lines: baseline to baseline is
 *    `1.2 * ((1 - k) * S_prev + k * S_next)` for the lines' largest font
 *    sizes `S` ({@link LINE_PITCH_EM}, 0.805); the 1.2em
 *    pitch held for all seven fonts measured (Arial, Times New Roman,
 *    Calibri, Georgia, Verdana, Segoe UI, Cambria, each within 0.3%).
 *  - With a wrap width (`a:bodyPr/@wrap` other than `none`, see
 *    `text-warp-envelope-wrap.ts`), each paragraph is first broken into rows
 *    at word boundaries; rows stack exactly like paragraphs do.
 *  - Lines are aligned against the widest line, and are NOT each stretched
 *    to the box: a short line keeps its natural width inside the block.
 *  - The block box is the union of every glyph's INK box vertically, and
 *    horizontally the union of ink boxes plus the full advance box of
 *    whitespace (a leading or trailing space widens the block).
 */
import { type EnvelopeBlockBox } from 'ooxml-core/drawingml/text-warp';
import type { EnvelopeAlign, EnvelopeFontSpec, EnvelopeSegmentInput, GlyphOutlineLookup } from './text-warp-envelope-types.js';
import type { GlyphOutlineCommand } from './text-warp-glyph-outline.js';
export { LINE_PITCH_EM } from 'ooxml-core/drawingml/text-warp';
/** One glyph placed in the unwarped block. */
export interface EnvelopeBlockGlyph {
    char: string;
    segmentIndex: number;
    font: EnvelopeFontSpec;
    /** Left advance edge (layout units). */
    x: number;
    /** Baseline (layout units). */
    baseline: number;
    advance: number;
    /** The glyph's outline at `(x, baseline)`, when obtainable. */
    outline?: GlyphOutlineCommand[];
    /** Ink box; `undefined` for whitespace. */
    ink?: EnvelopeBlockBox;
}
/** The unwarped block: glyphs per paragraph plus the box the warp normalises by. */
export interface EnvelopeBlockLayout {
    /** Every paragraph's glyphs, in order (all of its wrapped rows together). */
    lines: EnvelopeBlockGlyph[][];
    /** How many rows each paragraph wrapped into (1 when it did not wrap). */
    rowCounts: number[];
    box: EnvelopeBlockBox | undefined;
}
/**
 * Lay out `paragraphs` (each a list of styled runs) unwarped, and measure
 * the block box. The box is `undefined` when nothing on any line has ink.
 * `wrapWidth` (see `envelopeWrapWidth`) breaks each paragraph into rows no
 * wider than it at word boundaries; `undefined` keeps every paragraph on one
 * row.
 */
export declare function layoutEnvelopeBlock(paragraphs: EnvelopeSegmentInput[][], align: EnvelopeAlign, getGlyphOutline?: GlyphOutlineLookup, wrapWidth?: number): EnvelopeBlockLayout;
//# sourceMappingURL=text-warp-envelope-block.d.ts.map