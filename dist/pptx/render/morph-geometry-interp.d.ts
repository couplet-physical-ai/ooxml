/**
 * Polygon normalisation and interpolation for shape-geometry morphing.
 *
 * Two outlines rarely share a vertex count or orientation, so direct
 * vertex-to-vertex interpolation produces garbage. This module resamples both
 * outlines to a common point count by walking each perimeter at uniform arc
 * length, normalises winding order, and rotates one ring so its first point
 * aligns with the other's. The result is two equal-length, like-oriented rings
 * that interpolate cleanly point-for-point.
 *
 * @module render/morph-geometry-interp
 */
import type { MorphPoint } from './morph-geometry.js';
/**
 * Resample a closed polygon to exactly `count` points spaced uniformly by arc
 * length around its perimeter.
 *
 * @param poly  The source polygon (treated as closed).
 * @param count Desired number of output points (>= 3).
 * @returns A new polygon with `count` evenly-spaced vertices.
 */
export declare function resamplePolygon(poly: MorphPoint[], count: number): MorphPoint[];
/**
 * Normalise two outlines into equal-length, like-oriented, rotation-aligned
 * rings ready for vertex-wise interpolation.
 *
 * @param fromPoly The outgoing outline polygon.
 * @param toPoly   The incoming outline polygon.
 * @param count    Common sample count (defaults to {@link OUTLINE_SAMPLE_COUNT}).
 * @returns A tuple of two normalised polygons of identical length.
 */
export declare function normalizeOutlinePair(fromPoly: MorphPoint[], toPoly: MorphPoint[], count?: number): [MorphPoint[], MorphPoint[]];
/**
 * Interpolate two normalised outlines at parameter `t` and serialise to an SVG
 * path `d` string (a single closed sub-path). Inputs should come from
 * {@link normalizeOutlinePair}; if lengths differ the shorter length is used.
 *
 * @param from The outgoing normalised polygon.
 * @param to   The incoming normalised polygon.
 * @param t    Interpolation parameter, clamped to [0, 1].
 * @returns An SVG path `d` string for the intermediate outline.
 */
export declare function interpolateOutline(from: MorphPoint[], to: MorphPoint[], t: number): string;
//# sourceMappingURL=morph-geometry-interp.d.ts.map