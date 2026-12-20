import type { PolygonLoop, PolygonPoint, PolygonRegion } from './polygon-types.js';
/** The four binary set operations. Combine is `xor`. */
export type PolygonBooleanOp = 'union' | 'intersect' | 'subtract' | 'xor';
/** Drop vertices that sit on the straight line between their neighbours. */
export declare function simplifyLoop(loop: readonly PolygonPoint[], tol: number): PolygonLoop;
/**
 * `a <op> b`. Inputs are read even-odd; the result is oriented inside-left
 * (see `./polygon-types`). An empty array means an empty result.
 */
export declare function booleanRegions(op: PolygonBooleanOp, a: readonly PolygonLoop[], b: readonly PolygonLoop[]): PolygonRegion;
/** Total filled area of an inside-left oriented region (holes subtract). */
export declare function regionArea(region: readonly PolygonLoop[]): number;
/** Re-orient an even-odd region inside-left by unioning it with nothing. */
export declare function normalizeRegion(region: readonly PolygonLoop[]): PolygonRegion;
/**
 * Split an inside-left region into its connected pieces: each outer loop plus
 * the holes directly inside it. Fragment uses this so two disjoint leftovers
 * become two shapes, as PowerPoint makes them.
 */
export declare function splitRegionComponents(region: readonly PolygonLoop[]): PolygonRegion[];
//# sourceMappingURL=polygon-boolean.d.ts.map