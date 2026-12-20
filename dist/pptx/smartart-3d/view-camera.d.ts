/**
 * Cameras for the `<pptx-three-view>` SmartArt scene: the face-on
 * orthographic framing every quick style starts from, and the whole-diagram
 * camera of a scene quick style (`SmartArt3DModel.camera`).
 *
 * Both frame the diagram's own bounds (letterboxed to the view's aspect) so
 * the z = 0 plane keeps the 2D layout's scale; a scene camera then turns the
 * diagram about its centre (see `render/smartart-3d-scene-camera.ts`) and, for
 * a perspective preset, looks at it from `distance` layout px away with a
 * field of view that still frames that plane at the same scale.
 *
 * Must not import `three` at runtime.
 *
 * @module smartart-3d/view-camera
 */
import type * as THREE from 'three';
import type { SmartArt3DBounds, SmartArt3DCamera } from '../render/smartart-3d-types.js';
import type { ThreeModule, ThreeViewSize } from '../three-view/types.js';
/** The camera for a model, framed for `size`. */
export declare function buildSmartArtViewCamera(three: ThreeModule, bounds: SmartArt3DBounds, sceneCamera: SmartArt3DCamera | undefined, size: ThreeViewSize): THREE.OrthographicCamera | THREE.PerspectiveCamera;
/** Re-frame a camera from {@link buildSmartArtViewCamera} for a new view size. */
export declare function fitSmartArtViewCamera(camera: THREE.OrthographicCamera | THREE.PerspectiveCamera, bounds: SmartArt3DBounds, size: ThreeViewSize): void;
//# sourceMappingURL=view-camera.d.ts.map