import type { EditGeometry, EditHandleRef, EditNodeRef, EditPoint, EditSegmentRef } from './edit-points-types.js';
/**
 * Move a vertex to `to`. Its two handles travel with it, so the curves either
 * side keep their shape near the vertex (PowerPoint behaves the same).
 */
export declare function moveEditNode(geometry: EditGeometry, ref: EditNodeRef, to: EditPoint): EditGeometry;
/**
 * Move one Bezier handle to `to`. A smooth or straight vertex swings its other
 * handle to stay collinear (see `constrainOppositeHandle`).
 */
export declare function moveEditHandle(geometry: EditGeometry, ref: EditHandleRef, to: EditPoint): EditGeometry;
/**
 * Bend a segment so the point originally at parameter `t` follows the pointer
 * to `to`. A straight segment becomes a curve first (PowerPoint converts it the
 * same way). Both controls move, weighted towards the nearer end, by exactly
 * the amount that puts `B(t)` on the pointer.
 */
export declare function bendEditSegment(geometry: EditGeometry, ref: EditSegmentRef, t: number, to: EditPoint): EditGeometry;
//# sourceMappingURL=edit-points-drag-ops.d.ts.map