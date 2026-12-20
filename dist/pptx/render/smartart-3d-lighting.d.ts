import type { SmartArt3DLighting } from './smartart-3d-solid-types.js';
import type { Vec3 } from './smartart-3d-types.js';
/** The resolved light for one solid: a key light plus a material response. */
export interface SmartArt3DLightModel {
    /** Unit vector toward the key (diffuse) light (diagram space: y-up, +z toward the viewer). */
    light: Vec3;
    /** The rig's specular lights (see `smartart-3d-light-rig.ts`). */
    highlights: SmartArt3DHighlight[];
    /** Share of the diffuse response that does not depend on the normal. */
    ambient: number;
    diffuse: number;
    /**
     * Linear per-channel factor the rig applies to every surface, including a
     * face-on one (see {@link RIG_FACE_READING}).
     */
    tint: [number, number, number];
}
/** One specular light, resolved to diagram space. */
export interface SmartArt3DHighlight {
    /** Unit vector toward the light. */
    direction: Vec3;
    /** Specular weight (material constant times the rig light's intensity). */
    weight: number;
    /** Specular exponent (material exponent times the rig light's sharpness). */
    exponent: number;
}
/** A vertex's shading: display colour = `fill * mul + add` (per channel, 0..1). */
export interface SmartArt3DShade {
    mul: number;
    add: number;
}
/**
 * Resolve the light model for a rig and an `a:sp3d/@prstMaterial`.
 *
 * @param perspective - the solid is seen through a perspective scene camera,
 *   which switches on the rig's own specular lights (see
 *   `smartart-3d-light-rig.ts`).
 * @param sceneCamera - the diagram is turned by a quick-style scene camera
 *   (perspective or not), which switches on the rig's own key light.
 */
export declare function resolveSmartArt3DLightModel(lighting: SmartArt3DLighting | undefined, material: string | undefined, perspective?: boolean, sceneCamera?: boolean): SmartArt3DLightModel;
/**
 * Shade one unit normal (diagram space).
 *
 * @param eye - unit direction from the surface point toward the camera. When
 *   omitted (a face-on, parallel view) the specular term is measured against a
 *   face-on surface, so a normal facing the viewer returns exactly
 *   `{ mul: 1, add: 0 }`. A perspective scene camera passes the real per-point
 *   direction instead, and its faces pick up the moving highlight a metal
 *   diagram shows in the Metallic Scene export.
 */
export declare function shadeSmartArt3DNormal(normal: Vec3, model: SmartArt3DLightModel, eye?: Vec3): SmartArt3DShade;
//# sourceMappingURL=smartart-3d-lighting.d.ts.map