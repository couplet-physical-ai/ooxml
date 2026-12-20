import type { PresetShapeGeometryDefinition } from 'ooxml-core/pptx';
/** OOXML angle unit: 60000ths of a degree. A full turn is 21,600,000. */
export declare const ANGLE_UNITS_PER_TURN = 21600000;
export declare const ANGLE_UNITS_PER_RADIAN: number;
/**
 * The `adj` keys that reach an ANGLE operand, transitively.
 *
 * `pie`, `arc`, `chord`, `blockArc` and the circular arrows adjust an angle in
 * 60000ths of a degree, so a linear projection of the pointer would be wrong
 * over anything but a tiny drag. Which keys those are is read off the data
 * rather than listed: a key is angular when it reaches an `arcTo` start/sweep
 * angle, or the angle operand (argument 1) of `cos` / `sin` / `tan`.
 * `blockArc`'s `adj3` also reaches `cos`, but as argument 0 (a radius), so it
 * correctly stays cartesian.
 */
export declare function angularAdjustmentKeys(def: PresetShapeGeometryDefinition): Set<string>;
/**
 * The `[min, max]` an adjustment is clamped to, read off the preset's own
 * `pin <lo> <key> <hi>` guide - the same pair `<ahXY minX maxX>` repeats.
 * `chevron`'s upper bound is the guide `maxAdj`, so the bound is resolved
 * against the evaluated variable map rather than assumed numeric.
 */
export declare function adjustmentRange(def: PresetShapeGeometryDefinition, key: string, vars: Map<string, number>, isAngular: boolean): {
    min: number;
    max: number;
};
/**
 * Every coordinate pair in an evaluated preset's path data, in order.
 *
 * The `d` strings come from this repo's own emitter, so the grammar is known
 * and {@link COMMAND_ARITY} is enough to walk it. The number alternative is
 * FIRST in the tokeniser so an exponent-form coordinate (`1e-7`) is consumed
 * whole rather than split at its `e` and mistaken for a command letter.
 */
export declare function pathCoordinates(paths: ReadonlyArray<{
    d: string;
}>): number[];
/** Evaluated path coordinates for `preset` at a given adjustment map. */
export declare function coordinatesAt(preset: string, width: number, height: number, adjustments: Record<string, number>): number[] | null;
/** One vertex's movement between two evaluations of the same preset. */
export interface VertexDisplacement {
    index: number;
    dx: number;
    dy: number;
}
/**
 * The vertex that moves most between two evaluations, and by how much.
 *
 * An adjustment usually moves several vertices by exactly the same amount (a
 * `roundRect`'s corner radius moves all eight arc ends; `plus` moves all
 * twelve). PowerPoint always puts the handle on the topmost, then leftmost, of
 * those, so ties are broken that way rather than by path order: `roundRect`'s
 * path begins at `(l, x1)`, and taking that would have given a handle that
 * slides DOWN the left edge instead of along the top edge as
 * `<ahXY gdRefX="adj"><pos x="x1" y="t"/></ahXY>` specifies.
 */
export declare function dominantDisplacement(base: number[], probe: number[]): VertexDisplacement | null;
//# sourceMappingURL=shape-adjustment-probe.d.ts.map