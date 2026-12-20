/**
 * How far a turned SmartArt diagram reaches past its element box, and the
 * camera framing that draws it there (see `three-view/view-overflow.ts`).
 *
 * Must not import `three` at runtime (it takes the module as a parameter).
 *
 * @module smartart-3d/view-overflow
 */
import type * as THREE from 'three';
import type { ThreeModule, ThreeViewOverflow, ThreeViewSize } from '../three-view/types.js';
type ViewCamera = THREE.OrthographicCamera | THREE.PerspectiveCamera;
/**
 * Frame `camera` for the element box plus the diagram's overflow, and return
 * that overflow. `turned` is false for a face-on diagram, which always fits
 * its box (no overflow is measured).
 */
export declare function frameSmartArtOverflow(three: ThreeModule, root: THREE.Object3D, camera: ViewCamera, size: ThreeViewSize, turned: boolean): ThreeViewOverflow;
export {};
//# sourceMappingURL=view-overflow.d.ts.map