/**
 * Whole-diagram camera for the SmartArt scene quick styles (framework-agnostic, pure). The camera
 * model, the fitted preset poses and the rotation matrix are the shared, DOM-free
 * `ooxml-core/diagram` scene camera (`diagram/scene-camera.ts`, which documents the convention and
 * the measurements), which Word and Excel's SVG painter uses too; this module keeps the
 * PowerPoint renderer's names and adds the eye position its lit scene needs.
 *
 * @module render/smartart-3d-scene-camera
 */
import { MEASURED_SQUARE_PX, resolveDiagramSceneCamera } from 'ooxml-core/diagram';
import type { SmartArt3DCamera } from './smartart-3d-solid-types.js';
import type { Vec3 } from './smartart-3d-types.js';
export { MEASURED_SQUARE_PX };
/** Presets the SmartArt scene quick styles use (plus their mirror images). */
export declare const SCENE_CAMERA_PRESETS: Readonly<Record<string, import("ooxml-core/diagram").DiagramScenePresetPose>>;
/**
 * The diagram camera for a quick style's `dgm:scene3d`, or `undefined` when
 * it leaves the diagram face-on.
 */
export declare const resolveSmartArt3DCamera: (scene: Parameters<typeof resolveDiagramSceneCamera>[0]) => SmartArt3DCamera | undefined;
/** The camera's rotation as a row-major 3x3 matrix (`R = Rz(rev) . Rx(lat) . Ry(-lon)`). */
export declare const smartArt3DCameraMatrix: (camera: SmartArt3DCamera) => number[];
/**
 * The camera position in diagram space (before the rotation), for per-point
 * view directions: `R^T . (0, 0, distance)`. `undefined` for a parallel
 * projection.
 */
export declare function smartArt3DEyeInDiagram(camera: SmartArt3DCamera): Vec3 | undefined;
//# sourceMappingURL=smartart-3d-scene-camera.d.ts.map