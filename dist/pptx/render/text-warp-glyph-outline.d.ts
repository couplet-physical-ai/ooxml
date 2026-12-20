/**
 * Per-point glyph-outline warping for the WordArt two-curve envelope.
 *
 * PowerPoint warps a glyph's actual vector outline point by point through
 * the envelope mapping (`text-warp-envelope-map.ts`). This module takes a
 * glyph's outline commands (from a parsed font file, see
 * `text-warp-outline-font-cache.ts`, or traced from the browser's own
 * rendering of the glyph, see `text-warp-glyph-trace.ts`), flattens every
 * straight line and Bezier curve into short segments, and maps each point
 * through the warp. Flattening matters: the warp bends straight lines (a
 * stem's top edge follows the `can` arc), so warping only a segment's end
 * points would keep it straight where PowerPoint curves it.
 */
import { type EnvelopeWarp } from 'ooxml-core/drawingml/text-warp';
/**
 * One drawing command of a glyph outline, in the unwarped layout coordinate
 * space (the glyph positioned at its layout origin and scaled to its font
 * size). Mirrors `opentype.js`'s `PathCommand` shape so a caller can pass its
 * commands through with only a field rename, without this module depending
 * on the `opentype.js` type directly.
 */
export type GlyphOutlineCommand = {
    readonly type: 'M';
    readonly x: number;
    readonly y: number;
} | {
    readonly type: 'L';
    readonly x: number;
    readonly y: number;
} | {
    readonly type: 'C';
    readonly x1: number;
    readonly y1: number;
    readonly x2: number;
    readonly y2: number;
    readonly x: number;
    readonly y: number;
} | {
    readonly type: 'Q';
    readonly x1: number;
    readonly y1: number;
    readonly x: number;
    readonly y: number;
} | {
    readonly type: 'Z';
};
/** A 2-D point. */
export interface OutlinePoint {
    x: number;
    y: number;
}
/**
 * Flatten `commands` into closed polylines (one per contour), splitting
 * straight lines so no piece is longer than `maxSegment`.
 */
export declare function flattenOutline(commands: readonly GlyphOutlineCommand[], maxSegment: number): OutlinePoint[][];
/** The ink bounding box of `commands` (curves included), or `undefined` when empty. */
export declare function outlineBounds(commands: readonly GlyphOutlineCommand[]): {
    left: number;
    top: number;
    right: number;
    bottom: number;
} | undefined;
/**
 * Build the warped SVG path `d` for one glyph's outline: every contour is
 * flattened (pieces no longer than `maxSegment` layout units) and each point
 * mapped through `warp`. Returns `undefined` for an empty outline (a
 * whitespace glyph), so a caller can tell "nothing to draw" from "no outline".
 */
export declare function buildWarpedGlyphOutlinePathD(commands: readonly GlyphOutlineCommand[], warp: EnvelopeWarp, maxSegment: number): string | undefined;
//# sourceMappingURL=text-warp-glyph-outline.d.ts.map