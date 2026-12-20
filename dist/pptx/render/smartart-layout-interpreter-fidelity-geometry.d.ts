/**
 * Fidelity corpus - pure geometry assertions for the SmartArt DiagramML
 * interpreter verification suite.
 *
 * Framework-free predicates used by the fidelity tests to check the STRUCTURAL
 * properties the interpreter must preserve (not pixel-parity with PowerPoint):
 * every rendered node stays inside the result viewBox, sibling rects do not
 * substantially overlap, and connector endpoints land on placed nodes. No DOM,
 * no framework code - only arithmetic over the `RenderedNode` view-models.
 */
import type { RenderedConnector, RenderedNode, RenderedRectNode } from './smartart-layout-types.js';
/** Parsed `"0 0 W H"` viewBox extents. */
export interface ViewExtent {
    w: number;
    h: number;
}
/** Read the `W`/`H` out of a `"0 0 W H"` viewBox string. */
export declare function parseViewBox(viewBox: string): ViewExtent;
/** Axis-aligned bounding box `[minX, minY, maxX, maxY]`. */
export interface Bounds {
    minX: number;
    minY: number;
    maxX: number;
    maxY: number;
}
/** Parse an SVG polygon `points` string into its bounding box. */
export declare function polygonBounds(points: string): Bounds;
/** Bounding box of a single rendered node, whatever its kind. */
export declare function nodeBounds(node: RenderedNode): Bounds;
/** True when every rendered node lies inside `[0,w] x [0,h]` (with tolerance). */
export declare function nodesWithinViewBox(nodes: readonly RenderedNode[], w: number, h: number, tol?: number): boolean;
/** Extract every `x,y` coordinate pair from an SVG path `d` string. */
export declare function pathPoints(d: string): Array<{
    x: number;
    y: number;
}>;
/** True when both endpoints (first + last path coords) sit inside the viewBox. */
export declare function connectorEndpointsWithin(connectors: readonly RenderedConnector[], w: number, h: number, tol?: number): boolean;
/**
 * Largest pairwise overlap between rects as a fraction of the smaller rect's
 * area (0 when nothing overlaps). Siblings should be near-zero.
 */
export declare function maxRectOverlapFraction(rects: readonly RenderedRectNode[]): number;
/** True when no two circles overlap (centre distance >= sum of radii - tol). */
export declare function circlesSeparated(circles: ReadonlyArray<{
    cx: number;
    cy: number;
    r: number;
}>, tol?: number): boolean;
//# sourceMappingURL=smartart-layout-interpreter-fidelity-geometry.d.ts.map