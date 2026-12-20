/**
 * The planar arrangement behind {@link booleanRegions}: every edge of every
 * input loop, split at every point where it meets another edge, with coincident
 * vertices merged and duplicate edges collapsed.
 *
 * Splitting first and classifying afterwards is what makes the boolean robust
 * where the older Sutherland-Hodgman path in core was not: a concave clip, a
 * shared edge, a hole, a vertex touching an edge are all just edges of the
 * arrangement, each classified on its own by sampling either side of it.
 *
 * @module render/merge-shapes/polygon-arrangement
 */
import type { PolygonLoop, PolygonPoint } from './polygon-types.js';
/** One edge of the arrangement between two canonical vertex indices. */
export interface ArrangementEdge {
    from: number;
    to: number;
}
/** Canonical vertices plus the undirected, de-duplicated edges between them. */
export interface Arrangement {
    vertices: PolygonPoint[];
    edges: ArrangementEdge[];
    /** Largest bounding-box dimension of the input; every tolerance scales from it. */
    scale: number;
}
/** Build the arrangement of every loop in `regions`. */
export declare function buildArrangement(regions: readonly (readonly PolygonLoop[])[]): Arrangement;
//# sourceMappingURL=polygon-arrangement.d.ts.map