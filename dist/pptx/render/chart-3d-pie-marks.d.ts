/**
 * WebGL geometry for the 3-D Pie (`chart-3d-pie-layout.ts`): one mesh per
 * slice (top, rim, the two cut faces, bottom) with baked vertex colours, and
 * the white slice seams PowerPoint draws (`a:ln` in `lt1`).
 *
 * Shading, fitted to `gt/chart-14,15`: the top face keeps the slice colour;
 * the rim darkens from the left toward the right, `max(0.385, 0.57 - 0.275
 * phi)` with `phi` the rim normal's angle to the right of straight toward the
 * viewer (radians). The flat cut faces of an exploded pie follow their own
 * rule, lighter turned right: `0.5 + 0.2 sin(phi)` (0.70 at +59 degrees,
 * 0.42 at -23, 0.39 at -59, 0.3 at -90 on `gt/chart-15`).
 *
 * @module chart-3d-pie-marks
 */
import type * as THREE from 'three';
import type { PieChartLayout, PieSlice } from './chart-3d-pie-layout.js';
type ThreeModule = typeof THREE;
/** Shade multiplier for a box-space normal (box -z faces the viewer); `cut` for a slice's flat cut face. */
export declare function pieFaceShade(nx: number, ny: number, nz: number, cut?: boolean): number;
export interface PieMarks {
    group: THREE.Group;
    meshes: THREE.Mesh[];
    /** Rebuild the slices (a drag preview). */
    setSlices: (slices: ReadonlyArray<PieSlice>) => void;
    dispose: () => void;
}
/** Build the slice meshes and seams of a pie layout. */
export declare function buildPieMarks(three: ThreeModule, layout: PieChartLayout): PieMarks;
export {};
//# sourceMappingURL=chart-3d-pie-marks.d.ts.map