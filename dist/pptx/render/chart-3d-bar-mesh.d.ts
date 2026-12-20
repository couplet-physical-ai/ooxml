/**
 * WebGL geometry for a right-angle-axes `bar3D` chart
 * (`chart-3d-oblique-layout.ts`): one box mesh per bar and the wall/floor
 * gridlines, in the oblique scene's frame (`chart-3d-view-scene.ts`).
 *
 * Scene frame: X/Y in chart px centred on the chart (Y up), Z = minus the
 * layout's world depth, so the scene camera's shear moves only what recedes.
 * A layout point `(x, y, z)` sits at scene
 * `(origin.x + x - W/2, H/2 - origin.y + y, -z)`, which the camera projects to
 * exactly the chart px `obliqueToScreen` returns.
 *
 * Box faces are flat `MeshBasicMaterial`s (PowerPoint shades box faces flat
 * in chart space, not by lighting) from `chart-3d-shading.ts`'s measured
 * multipliers. Gridlines are drawn in the scene rather than the SVG overlay
 * because bars must hide the back-wall lines behind them.
 *
 * @module chart-3d-bar-mesh
 */
import type * as THREE from 'three';
import type { ObliqueBar, ObliqueChartLayout } from './chart-3d-oblique-layout.js';
type ThreeModule = typeof THREE;
export interface Chart3DBarMeshResult {
    group: THREE.Group;
    /** One mesh per bar, same order as `layout.bars`; carries `{ seriesIndex, categoryIndex }` in `userData`. */
    meshes: THREE.Mesh[];
    dispose: () => void;
}
/** Scene position of a layout world point. */
export declare function obliqueToScene(layout: ObliqueChartLayout, svgWidth: number, svgHeight: number, p: readonly [number, number, number]): [number, number, number];
/**
 * Place (and for a `c:shape` bar, reshape and reshade) a bar's mesh at a
 * bar's current world box. Used at build time and for the drag preview.
 */
export declare function placeObliqueBarMesh(three: ThreeModule, mesh: THREE.Mesh, layout: ObliqueChartLayout, svgWidth: number, svgHeight: number, bar: ObliqueBar): void;
/** Build the bar boxes and gridlines of an oblique layout into a new group. */
export declare function buildChart3DBarMeshes(three: ThreeModule, layout: ObliqueChartLayout, svgWidth: number, svgHeight: number): Chart3DBarMeshResult;
export {};
//# sourceMappingURL=chart-3d-bar-mesh.d.ts.map