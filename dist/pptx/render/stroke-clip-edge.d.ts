/**
 * `stroke-clip-edge`: the outer edge of a widened outline clip, as path data
 * the outline overlay strokes once more so the fill never shows along it.
 *
 * A shape's fill is its wrapper's background, and the wrapper is clipped to
 * the geometry widened by half the outline (`stroke-clip-outset`), so the fill
 * reaches the clip's edge too. The outline ends exactly there, and wherever it
 * only partly covers an edge pixel (anti-aliasing, a mitred point) the fill
 * underneath showed through: issue #144's white map markers grew an orange
 * fringe, plainest at fit zoom where the slide is scaled down. Stroking this
 * edge a couple of device pixels wide in the outline's own paint puts solid
 * outline under every pixel the clip cuts through; the clip trims the half
 * that lies outside it, and the inner half lies on the outline it matches.
 *
 * @module render/stroke-clip-edge
 */
import type { Point, StrokeClipJoin } from './stroke-clip-outset.js';
/**
 * One ring offset away from the shape's fill by `half`, joined as `join` joins.
 * `away` 1 offsets to the right of the direction of travel (y down), -1 to the left.
 */
export declare function offsetRing(pts: readonly Point[], half: number, join: StrokeClipJoin, away: 1 | -1): Point[];
/**
 * Path data along the outer edge of the clip `outsetClipPathForStroke` builds
 * for the same outline, or `undefined` when it cannot be traced.
 *
 * @param d           The outline's path data in element pixels.
 * @param strokeWidth The width the clip was widened for.
 * @param join        The outline's join, which shapes the clip's corners.
 */
export declare function outerStrokeEdgePath(d: string, strokeWidth: number, join: StrokeClipJoin): string | undefined;
//# sourceMappingURL=stroke-clip-edge.d.ts.map