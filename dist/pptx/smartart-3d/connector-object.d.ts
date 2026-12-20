/**
 * The connector poly-lines of a SmartArt 3D model (cycle arcs, timeline axis and arrowheads,
 * bending-process arrows, hierarchy elbows), for `view-scene.ts`.
 *
 * `SmartArt3DModel.connectors` was built from the layout's connector paths but never drawn, so
 * every family that joins its nodes with lines rendered as disconnected shapes in 3D.
 *
 * Must not import `three` at runtime (it takes the module as a parameter).
 *
 * @module smartart-3d/connector-object
 */
import type * as THREE from 'three';
import type { SmartArt3DConnector } from '../render/smartart-3d-types.js';
import type { ThreeModule } from '../three-view/types.js';
import type { Disposable } from './flat-mesh-object.js';
/**
 * One `Line` per connector with at least two points. They sit on the base plane under the nodes,
 * as PowerPoint draws its connectors, so a node's face covers a line that runs behind it.
 */
export declare function buildConnectorLines(three: ThreeModule, connectors: readonly SmartArt3DConnector[], disposables: Disposable[]): THREE.Line[];
//# sourceMappingURL=connector-object.d.ts.map