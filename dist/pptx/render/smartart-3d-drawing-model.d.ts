/**
 * Three.js SmartArt renderer - pure model builder for the CACHED DRAWING path.
 *
 * Converts a SmartArt element's cached `drawingShapes` (`ppt/diagrams/
 * drawing*.xml`, the exact geometry PowerPoint itself drew and the 2D SVG
 * renderer already projects via {@link projectDrawingShapes}) into a
 * framework/three-agnostic {@link SmartArt3DModel}. This is the PREFERRED
 * source for the 3D renderer (PowerPoint parity): the layout-engine path in
 * `smartart-3d-model.ts` is a fallback for elements with no cached drawing.
 *
 * FLAT quick styles (Simple Fill, White Outline, Subtle, Moderate, Intense):
 * every shape is coplanar (z separated only by a tiny per-paint-order epsilon
 * to avoid z-fighting where SmartArt stacks an unfilled label shape over a
 * painted one), unlit, and framed by an orthographic camera matching the 2D
 * SVG viewBox exactly. BEVEL and SCENE quick styles (see
 * `resolveSmartArt3DStylePath`) keep the same meshes and add a lit solid,
 * gradient, light rig and (scene only) a whole-diagram camera, via
 * `smartart-3d-drawing-solid.ts`.
 *
 * No `three` import: this module returns plain data: three.js Shape/geometry
 * construction happens in `smartart-3d/view-scene.ts`, which has `ctx.three`.
 *
 * @module render/smartart-3d-drawing-model
 */
import type { PptxSmartArtData } from 'ooxml-core/pptx';
import type { SmartArt3DModel } from './smartart-3d-types.js';
/**
 * Build the 3D model directly from a SmartArt element's cached
 * `drawingShapes`, or `undefined` when it has none (caller falls back to the
 * layout-engine model).
 */
export declare function buildSmartArt3DDrawingModel(data: PptxSmartArtData): SmartArt3DModel | undefined;
//# sourceMappingURL=smartart-3d-drawing-model.d.ts.map