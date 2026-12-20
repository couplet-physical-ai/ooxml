/**
 * The label of a lit SmartArt 3D mesh (bevel / scene quick styles): the same
 * canvas-texture plane the flat path draws, tinted by the light rig, and
 * stacked into a solid when the quick style extrudes the text itself
 * (`render/smartart-3d-text-extrusion.ts`).
 *
 * Must not import `three` at runtime (it takes the module as a parameter).
 *
 * @module smartart-3d/lit-text-object
 */
import type * as THREE from 'three';
import type { SmartArt3DLightModel } from '../render/smartart-3d-lighting.js';
import type { SmartArt3DMesh } from '../render/smartart-3d-types.js';
import type { ThreeModule } from '../three-view/types.js';
import type { Disposable } from './flat-mesh-object.js';
/** Add the lit label (flat or extruded) of `mesh` to `group`. */
export declare function buildLitTextObject(three: ThreeModule, mesh: SmartArt3DMesh, group: THREE.Group, light: SmartArt3DLightModel, disposables: Disposable[]): void;
//# sourceMappingURL=lit-text-object.d.ts.map