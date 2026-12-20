/**
 * The right-angle-axes (`c:view3D/@rAngAx=1`) variant of the perspective
 * chart camera (`chart-3d-persp-view.ts`), for the line / area / surface box:
 * PowerPoint draws such a chart as an oblique projection, like the bar chart
 * (`chart-3d-oblique-layout.ts`): the front plane is flat and each unit of
 * depth shifts `sin(rotY)` right and `sin(rotX)` up.
 *
 * The oblique camera plugs into the same `PerspView` pipeline: its "camera
 * space" is the box-centred point with depth folded in (`Z = 1`), so
 * `perspToScreen`, the rect fit and the labels work unchanged.
 *
 * @module chart-3d-persp-oblique
 */
import type * as THREE from 'three';
import type { PerspBox, PerspCamera, PerspView } from './chart-3d-persp-view.js';
type ThreeModule = typeof THREE;
/** An oblique camera's depth shear, screen units per unit of depth. */
export interface PerspOblique {
    /** Rightward shift per unit of depth, `sin(rotY)`. */
    shearX: number;
    /** Upward shift per unit of depth, `sin(rotX)`. */
    shearY: number;
}
/** The oblique camera for a box and its `c:view3D` angles (degrees). */
export declare function perspObliqueCameraFor(box: PerspBox, rotXDeg: number, rotYDeg: number): PerspCamera;
/** Oblique "camera space": box-centred, depth sheared in, `Z = 1`. */
export declare function perspObliqueToCamera(box: PerspBox, oblique: PerspOblique, p: readonly [number, number, number]): [number, number, number];
/**
 * A three.js camera for an oblique view: an affine projection of the
 * box-centred space of {@link perspObliqueBoxMatrix}, nearer depth drawn in
 * front. Its inverse unprojects to straight rays, so picking works as for the
 * perspective camera.
 */
export declare function buildPerspObliqueCamera(three: ThreeModule, view: PerspView, oblique: PerspOblique, svgWidth: number, svgHeight: number): THREE.Camera;
/** Box space to the box-centred space of {@link buildPerspObliqueCamera}. */
export declare function perspObliqueBoxMatrix(three: ThreeModule, box: PerspBox): THREE.Matrix4;
export {};
//# sourceMappingURL=chart-3d-persp-oblique.d.ts.map