/**
 * Resolve an explicit `a:camera/a:rot`/`@fov`/`@zoom` override into a
 * {@link CameraTransform} (framework-agnostic).
 *
 * Split out of `visual-3d-camera.ts`'s `getCameraTransform` to keep that file
 * under the repo's ~300 LOC guideline; see `visual-3d-camera-parametric.ts`'s
 * module doc comment for the actual camera model and its COM validation.
 *
 * @module render/visual-3d-camera-override
 */
import type { CameraTransform, Scene3dParams } from './visual-3d-camera.js';
import type { ElementSizePx } from './visual-3d-camera-fov.js';
/** The one preset field this module needs: its reference perspective distance, when it has one. */
export interface ExplicitOverridePresetHint {
    perspectiveRefPx?: number;
}
/**
 * Build the `matrix3d` transform for a scene3d that carries an explicit
 * camera override (`hasExplicitOverride` is true at the call site). Uses the
 * SAME kind of exact homography the preset table stores, via
 * `visual-3d-camera-parametric`'s general camera function, instead of the
 * legacy `rotateX`/`rotateY` + centred `perspective()` approximation this
 * replaces.
 *
 * `panelHintRotateX`/`panelHintRotateY` are the preset-default fallback hints
 * (used only if the override carries no rotation on that axis).
 */
export declare function resolveExplicitOverrideCameraTransform(scene3d: Scene3dParams, preset: ExplicitOverridePresetHint | undefined, elementSize: ElementSizePx | undefined, panelHintRotateX: number, panelHintRotateY: number): CameraTransform;
