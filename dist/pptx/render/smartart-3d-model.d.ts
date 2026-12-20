/**
 * Three.js SmartArt renderer - pure model builder.
 *
 * Converts the 2D {@link SmartArtLayoutResult} (rect/circle/polygon view-models
 * produced by `computeSmartArtLayout`) into a framework-agnostic, three-agnostic
 * {@link SmartArt3DModel} of extruded meshes + connectors. No `three` import.
 */
import type { PptxSmartArtNode } from 'ooxml-core/pptx';
import type { SmartArt3DModel, SmartArt3DModelOptions } from './smartart-3d-types.js';
import type { SmartArtLayoutResult } from './smartart-layout-types.js';
/**
 * Build the pure 3D model for a SmartArt element from its 2D layout result.
 *
 * @param layout  Output of `computeSmartArtLayout`.
 * @param options Depth/bevel/background tunables.
 */
export declare function buildSmartArt3DModel(layout: SmartArtLayoutResult, options?: SmartArt3DModelOptions): SmartArt3DModel;
/**
 * Collect the ids of nodes (including nested children) that opt out of
 * PowerPoint's "coherent 3-D" per-node bevel variation via
 * `dgm:prSet/@coherent3DOff`. Every binding's 3D SmartArt renderer calls this
 * once from the element's `smartArtData.nodes` and passes the result as
 * {@link SmartArt3DModelOptions.coherent3DOffNodeIds}.
 */
export declare function collectCoherent3DOffNodeIds(nodes: readonly PptxSmartArtNode[]): ReadonlySet<string>;
//# sourceMappingURL=smartart-3d-model.d.ts.map