/**
 * Closed-polygon ("ring") helpers for the lit SmartArt 3D solids: clean-up,
 * orientation, per-edge normals and a mitred inward/outward offset
 * (framework-agnostic, pure).
 *
 * @module render/smartart-3d-ring
 */
import type { Point2 } from './smartart-3d-types.js';
/** Drop repeated consecutive points and the closing duplicate of the first point. */
export declare function cleanRing(points: readonly Point2[]): Point2[];
/** Shoelace signed area: positive for a counter-clockwise ring in y-up space. */
export declare function ringSignedArea(ring: readonly Point2[]): number;
/** A cleaned, counter-clockwise (y-up) copy of `points`. */
export declare function toCcwRing(points: readonly Point2[]): Point2[];
/**
 * Unit inward normal of every edge `i -> i + 1` of a counter-clockwise ring
 * (the interior is on the edge's left).
 */
export declare function ringEdgeNormals(ring: readonly Point2[]): Point2[];
/**
 * Offset a counter-clockwise ring by `distance` along its inward normals
 * (negative grows it). Each vertex moves along its mitre, clipped at
 * {@link MITER_LIMIT} times the distance so a sharp spike stays bounded.
 */
export declare function offsetRing(ring: readonly Point2[], distance: number): Point2[];
/**
 * The in-plane inward direction to shade each edge's two ends with.
 *
 * `result[i]` is `[atStart, atEnd]` for edge `i -> i + 1`. Where the ring
 * turns by less than `smoothDeg` (a curve's tessellation) the two edges share
 * the averaged normal, so a circle shades smoothly; at a real corner each
 * edge keeps its own normal, so a rectangle's sides shade flat.
 */
export declare function ringShadingNormals(ring: readonly Point2[], smoothDeg?: number): Array<[Point2, Point2]>;
//# sourceMappingURL=smartart-3d-ring.d.ts.map