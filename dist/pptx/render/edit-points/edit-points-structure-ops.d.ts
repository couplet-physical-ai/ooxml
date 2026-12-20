import type { EditGeometry, EditNodeRef, EditPointNodeType, EditSegmentRef } from './edit-points-types.js';
/** Insert a vertex on a segment at parameter `t` without changing the outline. */
export declare function addEditPoint(geometry: EditGeometry, ref: EditSegmentRef, t: number): {
    geometry: EditGeometry;
    node: EditNodeRef;
} | undefined;
/**
 * Remove a vertex, joining its two neighbours with one segment (a line when
 * both sides were lines, otherwise a curve keeping the outer handles).
 * Refused when it would leave nothing to draw.
 */
export declare function deleteEditPoint(geometry: EditGeometry, ref: EditNodeRef): EditGeometry | undefined;
/** Open a closed path at a vertex: the vertex becomes both its start and end. */
export declare function openEditPathAtNode(geometry: EditGeometry, ref: EditNodeRef): EditGeometry | undefined;
/**
 * Remove a segment. A closed path opens there; an open path splits in two
 * (dropping any piece left with a single vertex).
 */
export declare function deleteEditSegment(geometry: EditGeometry, ref: EditSegmentRef): EditGeometry | undefined;
/**
 * Close an open path: a straight segment joins its end back to its start, or
 * the two ends merge when they already coincide.
 */
export declare function closeEditPath(geometry: EditGeometry, subpath: number): EditGeometry | undefined;
/** Make a segment straight or curved. */
export declare function setEditSegmentKind(geometry: EditGeometry, ref: EditSegmentRef, kind: 'line' | 'curve'): EditGeometry | undefined;
/**
 * Set a vertex's type. Smooth and Straight turn the adjoining segments into
 * curves and align both handles along the line through the neighbouring
 * vertices (Smooth also equalises their lengths); Corner only relabels.
 */
export declare function setEditNodeType(geometry: EditGeometry, ref: EditNodeRef, type: EditPointNodeType): EditGeometry | undefined;
//# sourceMappingURL=edit-points-structure-ops.d.ts.map