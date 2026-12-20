/**
 * Per-vertex colour factors for a lit SmartArt 3D solid (framework-agnostic,
 * pure).
 *
 * The three.js layer paints a solid with `MeshBasicMaterial` (base colour or
 * gradient map) times a per-vertex colour. This module computes that vertex
 * colour so the displayed (sRGB) result is `base * mul + add` from
 * `shadeSmartArt3DNormal`, with the division done in linear space because
 * three multiplies linear values.
 *
 * @module render/smartart-3d-vertex-shading
 */
import type { SmartArt3DLightModel } from './smartart-3d-lighting.js';
import type { Point2, Vec3 } from './smartart-3d-types.js';
/** An sRGB colour, channels 0..1. */
export type Rgb = [number, number, number];
/** sRGB channel (0..1) -> linear. */
export declare function srgbToLinear(c: number): number;
/** `#rrggbb` -> sRGB channels 0..1 (black when unparsable). */
export declare function hexToRgb(hex: string): Rgb;
/**
 * Vertex colours (3 floats per vertex, linear factors) for a triangle list.
 *
 * @param positions - mesh-local xyz per vertex.
 * @param normals - mesh-local unit normals per vertex.
 * @param baseAt - the sRGB base colour painted at a mesh-local point.
 * @param eye - camera position in mesh-local space, for a perspective scene
 *   camera; omitted for a parallel view.
 *
 * The light is fixed to the diagram, not the camera: a scene camera turning
 * the diagram does not relight its faces (the scene-style exports keep every
 * face at the same colour however far it is turned).
 */
export declare function shadeSmartArt3DVertices(positions: readonly number[], normals: readonly number[], baseAt: (p: Point2) => Rgb, model: SmartArt3DLightModel, eye?: Vec3): Float32Array;
//# sourceMappingURL=smartart-3d-vertex-shading.d.ts.map