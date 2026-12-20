/**
 * Plain polygon types for the Merge Shapes boolean engine.
 *
 * A region is a list of closed loops read with the even-odd rule on input.
 * Every region the engine RETURNS is additionally oriented so its inside lies
 * to the left of each edge (outer loops have positive signed area, holes
 * negative), which makes even-odd and non-zero fills agree on it.
 *
 * @module render/merge-shapes/polygon-types
 */
/** A 2D point in slide pixels. */
export interface PolygonPoint {
    x: number;
    y: number;
}
/** One closed loop; the closing edge back to the first point is implicit. */
export type PolygonLoop = PolygonPoint[];
/** A filled area: a set of loops (outer boundaries and holes). */
export type PolygonRegion = PolygonLoop[];
/** Shoelace signed area; positive when the inside is on the left of each edge. */
export declare function signedLoopArea(loop: readonly PolygonPoint[]): number;
/** Even-odd point-in-region test (ray casting against every loop). */
export declare function isPointInRegion(p: PolygonPoint, loops: readonly PolygonLoop[]): boolean;
/** Axis-aligned bounds of a set of loops, or null when there are no points. */
export declare function polygonRegionBounds(loops: readonly PolygonLoop[]): {
    x: number;
    y: number;
    width: number;
    height: number;
} | null;
//# sourceMappingURL=polygon-types.d.ts.map