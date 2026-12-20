/**
 * The band of each half a morphing text piece shows (see `morph-text-pieces`).
 *
 * A piece is a copy of the whole box clipped to the words it owns. Cut along
 * the line boxes, the clip slices off whatever hangs past them (descenders,
 * italic overhangs, accents) and, when lines sit tight, shows the hanging
 * glyphs of the neighbouring line a second time. With the glyphs' ink measured
 * (`morph-text-ink`), the edge between two lines instead steps along the gap
 * between the ink of the line above and the ink of the line below: at the
 * line boxes' shared edge wherever that is clear, else as close to it as the
 * gap allows, and through the middle of the overlap where the two lines' glyph
 * boxes genuinely overlap. The pieces of neighbouring lines share that edge,
 * so they tile the box without a gap or a double.
 *
 * Words on one line part halfway between their ink (else their advances).
 *
 * @module render/morph-text-bands
 */
import type { MorphTextLayout, MorphTextRect } from './morph-text-lines.js';
/** One step of a band edge: at height `y` from `x0` to `x1`. */
export interface MorphTextEdgeStep {
    x0: number;
    x1: number;
    y: number;
}
/** A band: its bounding rectangle, and the stepped top and bottom edges when ink was measured. */
export interface MorphTextBand extends MorphTextRect {
    topEdge?: MorphTextEdgeStep[];
    bottomEdge?: MorphTextEdgeStep[];
}
/** How far an open band edge (a line's outer end, the first or last line) reaches. */
export declare const OPEN_EDGE_PX = 2000;
/** Every edge between consecutive lines of `layout`. */
export declare function morphTextBoundaries(layout: MorphTextLayout): (MorphTextEdgeStep[] | undefined)[];
/**
 * The band of `layout` a run of words `[first, last]` owns, open at the outer
 * edges.
 *
 * @param boundaries - The layout's {@link morphTextBoundaries}.
 */
export declare function morphTextBandOf(layout: MorphTextLayout, first: number, last: number, boundaries: readonly (MorphTextEdgeStep[] | undefined)[]): MorphTextBand;
/** The band's outline, clockwise from its top-left corner, as `[x, y]` points. */
export declare function morphTextBandOutline(band: MorphTextBand): [number, number][];
//# sourceMappingURL=morph-text-bands.d.ts.map