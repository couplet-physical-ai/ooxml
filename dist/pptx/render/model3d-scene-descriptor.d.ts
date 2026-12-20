/**
 * Pure decision function: authored PowerPoint 3D scene data -> a
 * framework-neutral three.js scene descriptor.
 *
 * `resolveModel3DSceneDescriptor` reads the camera, model transform and lights
 * parsed by core (`Model3DSceneData`) and returns plain numbers/strings. All
 * lengths in the descriptor are METRES (EMU / 914400); the three.js applier
 * ({@link ./model3d-scene-apply}) converts metres into fitted scene units once
 * the model's size is known. When nothing is authored the descriptor reproduces
 * the viewer's long-standing default framing and lights.
 *
 * NOTE: not yet verified against PowerPoint renders (axis handedness of
 * `am3d:rot` and orthographic scale are unconfirmed).
 */
import type { Model3DSceneData } from 'ooxml-core/pptx';
/** Default vertical field of view (degrees) used when none is authored. */
export declare const DEFAULT_MODEL3D_FOV_DEG = 50;
/** Plain 3-tuple. */
export type Vec3Tuple = readonly [number, number, number];
/** Camera part of the descriptor. */
export interface Model3DCameraDescriptor {
    /** `authored` = derived from `am3d:camera`; `default` = built-in framing. */
    framing: 'authored' | 'default';
    kind: 'perspective' | 'orthographic';
    fovDeg: number;
    /** Metres in model space (`authored`) or fitted scene units (`default`). */
    position: Vec3Tuple;
    up: Vec3Tuple;
    /** Look-at target, same space as `position`. */
    target: Vec3Tuple;
}
/** Model placement part of the descriptor. */
export interface Model3DTransformDescriptor {
    /** Metres per model unit; `undefined` means "unknown, keep the fitted size". */
    meterPerModelUnit?: number;
    scale: Vec3Tuple;
    /** Euler XYZ rotation in degrees. */
    rotationDeg: Vec3Tuple;
    /** Offset applied before scale/rotation, in the same units as postTranslate. */
    preTranslate?: Vec3Tuple;
    /** Offset applied after scale/rotation, metres. */
    postTranslate: Vec3Tuple;
}
/** One three.js light. */
export interface Model3DLightDescriptor {
    kind: 'ambient' | 'point' | 'spot' | 'directional';
    /** `#rrggbb`. */
    color: string;
    intensity: number;
    /** Metres (authored) or scene units (default lights). */
    position?: Vec3Tuple;
    /** Direction the light travels; directional/spot only. */
    direction?: Vec3Tuple;
    /** Spot cone half-angle in degrees. */
    spotAngleDeg?: number;
}
/** Framework-neutral scene descriptor consumed by the three.js applier. */
export interface Model3DSceneDescriptor {
    /** `true` when any of camera/transform/lights came from the file. */
    authored: boolean;
    camera: Model3DCameraDescriptor;
    /** `true` when `lights` came from the file (positions are then metres). */
    lightsAuthored: boolean;
    /** `undefined` when no `am3d:trans` was authored. */
    transform?: Model3DTransformDescriptor;
    lights: Model3DLightDescriptor[];
}
/** The built-in camera (unchanged pre-existing framing). */
export declare const DEFAULT_MODEL3D_CAMERA: Model3DCameraDescriptor;
/** The built-in lights (unchanged pre-existing rig). */
export declare const DEFAULT_MODEL3D_LIGHTS: readonly Model3DLightDescriptor[];
/**
 * Turn parsed 3D scene data into a three.js scene descriptor. With no data
 * (or no authored camera / lights) the matching part falls back to the default
 * framing / lights, so `resolveModel3DSceneDescriptor(undefined)` equals the
 * previous hard-coded setup.
 */
export declare function resolveModel3DSceneDescriptor(scene: Model3DSceneData | undefined): Model3DSceneDescriptor;
//# sourceMappingURL=model3d-scene-descriptor.d.ts.map