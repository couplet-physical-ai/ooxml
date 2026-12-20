/**
 * Small shared utilities for the Edit Points operations: cloning, addressing
 * and the vector arithmetic every op repeats.
 *
 * @module render/edit-points/edit-points-geometry-utils
 */
import type { CubicBezier } from './edit-points-bezier.js';
import type { EditGeometry, EditNodeRef, EditPoint, EditSegment, EditSegmentRef, EditSubpath } from './edit-points-types.js';
export declare function cloneSegment(seg: EditSegment): EditSegment;
export declare function cloneSubpath(sub: EditSubpath): EditSubpath;
export declare function cloneGeometry(geometry: EditGeometry): EditGeometry;
/** The index of the node a segment ends on. */
export declare function segmentEndIndex(sub: EditSubpath, segment: number): number;
/** Whether `ref` addresses a real node. */
export declare function hasNode(geometry: EditGeometry, ref: EditNodeRef): boolean;
/** Whether `ref` addresses a real segment. */
export declare function hasSegment(geometry: EditGeometry, ref: EditSegmentRef): boolean;
/** The segment as a cubic (a line becomes the equivalent straight cubic). */
export declare function segmentAsCubic(sub: EditSubpath, segment: number): CubicBezier;
export declare function thirdPoint(a: EditPoint, b: EditPoint, t: number): EditPoint;
/** Turn a line segment into a (still straight-looking) curve in place. */
export declare function ensureCurve(sub: EditSubpath, segment: number): void;
/** The control handles either side of a node, when those segments are curves. */
export declare function nodeHandles(sub: EditSubpath, node: number): {
    inSeg?: number;
    outSeg?: number;
    inHandle?: EditPoint;
    outHandle?: EditPoint;
};
/**
 * Re-impose a smooth / straight node's constraint after one of its handles
 * moved: the OTHER handle swings to stay collinear through the node, keeping
 * its own length (straight) or matching the moved one (smooth).
 */
export declare function constrainOppositeHandle(sub: EditSubpath, node: number, moved: 'in' | 'out'): void;
//# sourceMappingURL=edit-points-geometry-utils.d.ts.map