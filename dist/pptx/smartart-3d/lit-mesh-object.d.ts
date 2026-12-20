import type { SmartArt3DLightModel } from '../render/smartart-3d-lighting.js';
import type { SmartArt3DMesh, Vec3 } from '../render/smartart-3d-types.js';
import type { ThreeModule } from '../three-view/types.js';
import type { MeshObject } from './flat-mesh-object.js';
/**
 * Build the complete `Object3D` for one lit mesh (in diagram space; a scene
 * camera's rotation is applied by the caller's parent group).
 *
 * @param eye - a perspective scene camera's position in diagram space.
 */
export declare function buildLitMeshObject(three: ThreeModule, mesh: SmartArt3DMesh, light: SmartArt3DLightModel, eye?: Vec3): MeshObject;
//# sourceMappingURL=lit-mesh-object.d.ts.map