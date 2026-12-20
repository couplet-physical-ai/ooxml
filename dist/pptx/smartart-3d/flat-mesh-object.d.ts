/**
 * Build the three.js `Object3D` for one flat `SmartArt3DMesh` (fill + stroke
 * outline + text label), for `view-scene.ts`.
 *
 * @module smartart-3d/flat-mesh-object
 */
import type * as THREE from 'three';
import type { SmartArt3DMesh } from '../render/smartart-3d-types.js';
import type { ThreeModule } from '../three-view/types.js';
/** Anything the scene must call `.dispose()` on when unmounted. */
export interface Disposable {
    dispose: () => void;
}
/** The built pieces for one mesh: the group to add to the scene, plus disposables. */
export interface MeshObject {
    group: THREE.Group;
    disposables: Disposable[];
}
/** Build the stroke outline (and hole outlines) as line loops. */
export declare function buildStrokeLines(three: ThreeModule, mesh: SmartArt3DMesh, disposables: Disposable[]): THREE.LineLoop[];
/** Build the text label plane, or `null` when the mesh has no text. */
export declare function buildTextPlane(three: ThreeModule, mesh: SmartArt3DMesh, group: THREE.Group, disposables: Disposable[]): void;
/** Build the complete `Object3D` for one flat mesh. */
export declare function buildFlatMeshObject(three: ThreeModule, mesh: SmartArt3DMesh): MeshObject;
//# sourceMappingURL=flat-mesh-object.d.ts.map