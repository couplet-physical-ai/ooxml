/**
 * A pen that turns a stream of path commands into the vertex-centric
 * {@link EditGeometry}, shared by every importer (structured `a:custGeom`
 * paths, SVG path strings from the preset engine, freeform drawing tools).
 *
 * @module render/edit-points/edit-points-pen
 */
import type { EditGeometry, EditPoint, EditSubpath, EditSubpathFillMode } from './edit-points-types.js';
/** Two points closer than this (local px) are the same vertex. */
export declare const EDIT_POINT_COINCIDENT_EPSILON = 0.01;
/** Accumulates sub-paths from pen commands. */
export declare class EditGeometryPen {
    private readonly subpaths;
    private current;
    private startPoint;
    private pen;
    private fillMode;
    private stroke;
    /** Paint flags applied to every sub-path started from now on. */
    setPaint(fillMode: EditSubpathFillMode | undefined, stroke: boolean | undefined): void;
    /** The current pen position. */
    get position(): EditPoint;
    moveTo(point: EditPoint): void;
    private ensureOpen;
    lineTo(point: EditPoint): void;
    curveTo(c1: EditPoint, c2: EditPoint, point: EditPoint): void;
    private push;
    close(): void;
    /** The finished geometry, with lone `moveTo`s dropped and node types inferred. */
    finish(): EditGeometry;
}
/** The segment arriving at node `i` (or undefined at an open start). */
export declare function incomingSegmentIndex(sub: EditSubpath, node: number): number | undefined;
/** The segment leaving node `i` (or undefined at an open end). */
export declare function outgoingSegmentIndex(sub: EditSubpath, node: number): number | undefined;
/**
 * Classify each vertex from its handles: a vertex whose in and out handles are
 * collinear through it is `smooth` when they are equally long and `straight`
 * otherwise; everything else (including a vertex between two lines) is a
 * `corner`, which is what PowerPoint reports for a converted preset.
 */
export declare function inferNodeTypes(sub: EditSubpath): void;
//# sourceMappingURL=edit-points-pen.d.ts.map