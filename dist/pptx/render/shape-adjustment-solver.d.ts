import type { AdjustmentAxisSolver, ShapeAdjustmentSolver } from './shape-adjustment-model.js';
/**
 * The guide value for a pointer at `(localX, localY)` in element-local px.
 *
 * Linear handles project the pointer onto the measured travel direction, which
 * for `roundRect` reduces exactly to the old `deltaX / (ss/100000)` formula.
 * Angular handles take the swept angle about the shape centre, so dragging the
 * end of a `pie` wedge halfway round the circle moves it halfway round.
 */
export declare function solveShapeAdjustmentValue(solver: ShapeAdjustmentSolver, localX: number, localY: number): number;
/**
 * The `shapeAdjustments` patch a pointer at `(localX, localY)` implies for a
 * handle: one entry per guide the handle drives.
 */
export declare function solveShapeAdjustments(solvers: readonly AdjustmentAxisSolver[], localX: number, localY: number): Record<string, number>;
//# sourceMappingURL=shape-adjustment-solver.d.ts.map