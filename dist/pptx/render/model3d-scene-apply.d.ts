/**
 * three.js applier for a {@link Model3DSceneDescriptor}.
 *
 * Builds the camera, lights and (optional) model wrapper for
 * `mountModel3D` from the pure descriptor. `three` is passed in by the caller
 * (it is an optional, dynamically imported peer), so this file only carries
 * type-only imports.
 */
import type * as THREE from 'three';
import type { Model3DSceneDescriptor } from './model3d-scene-descriptor.js';
type ThreeModule = typeof THREE;
/**
 * Scene units per metre. The model is auto-fitted to a 2-unit cube, so one
 * metre spans `2 / (maxModelDim * meterPerModelUnit)` units. Without an
 * authored `meterPerModelUnit` the authored camera distance is normalised to
 * the default distance so the model still fills the view sensibly.
 */
export declare function computeMetresToSceneScale(desc: Model3DSceneDescriptor, maxModelDim: number): number;
/** The objects `mountModel3D` needs, built from a descriptor. */
export interface Model3DRig {
    camera: THREE.PerspectiveCamera | THREE.OrthographicCamera;
    lights: THREE.Object3D[];
    /** Camera-to-target distance in scene units (for orbit limits). */
    distance: number;
    /** Wrap the fitted model with the authored scale/rotation/offset, if any. */
    placeModel: (model: THREE.Object3D) => THREE.Object3D;
    /** Re-fit the camera after a viewport aspect change. */
    setAspect: (aspect: number) => void;
}
/** Build camera, lights and model placement for a descriptor. */
export declare function buildModel3DRig(three: ThreeModule, desc: Model3DSceneDescriptor, aspect: number, maxModelDim: number): Model3DRig;
export {};
//# sourceMappingURL=model3d-scene-apply.d.ts.map