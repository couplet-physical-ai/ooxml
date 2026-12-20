/**
 * `<pptx-three-view>` scene module for 3D SmartArt.
 *
 * Flat quick styles (Simple Fill, White Outline, Subtle, Moderate, Intense):
 * every mesh is a zero-depth `ShapeGeometry` face, unlit (`MeshBasicMaterial`),
 * under a fixed orthographic camera framing the diagram's own viewBox
 * (`model.bounds`) - the same geometry/fills/text the 2D SVG renderer draws,
 * built by `render/smartart-3d-drawing-model.ts`.
 *
 * Bevel and scene quick styles (`model.styleCategory` `'bevel'`/`'scene'`):
 * each mesh becomes a lit solid (`lit-mesh-object.ts`: bevel bands,
 * extrusion, contour, per-vertex shading from the model's light rig). A scene
 * style also turns the whole diagram by its quick-style camera
 * (`model.camera`, `view-camera.ts`).
 *
 * The camera is fixed (no orbit): PowerPoint never turns a SmartArt under the
 * pointer, and dragging the element to move it must not rotate the diagram.
 *
 * Must not import `three` at runtime (use `ctx.three`): this module is
 * reachable from the main barrel through the scene registry.
 *
 * @module smartart-3d/view-scene
 */
import type { SmartArt3DModel } from '../render/smartart-3d-types.js';
import type { ThreeViewContext, ThreeViewScene } from '../three-view/types.js';
export declare function mountSmartArt3DView(model: SmartArt3DModel, ctx: ThreeViewContext): Promise<ThreeViewScene>;
//# sourceMappingURL=view-scene.d.ts.map