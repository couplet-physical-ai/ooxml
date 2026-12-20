/**
 * CSS approximation of OOXML 3D material presets (framework-agnostic).
 *
 * Since a DOM-based renderer cannot use Three.js, material properties
 * (roughness, metalness, transparency) are approximated with CSS filters,
 * box-shadow variations, opacity and gradient overlays. Moved here verbatim
 * from React's `material-presets.ts` so every binding shares one source of
 * truth; the React/Vue/Angular layers re-export these.
 *
 * Each material maps to:
 * - `filter`: brightness, contrast, saturate, sepia adjustments
 * - `boxShadow`: inset specular highlight simulation
 * - `opacity`: transparency for translucent materials
 * - `backgroundImage`: gradient overlay for specular/environment reflections
 * - `mixBlendMode`: optional blend mode token for the fill overlay
 *
 * @module render/visual-3d-materials
 */
import type { MaterialPresetType } from 'ooxml-core/pptx';
/** CSS overrides that approximate an OOXML 3D material preset. */
export interface MaterialCssOverrides {
    /** Extra CSS filter chain to append (e.g. "brightness(1.1) saturate(1.2)"). */
    filter?: string;
    /** Opacity override (0–1). */
    opacity?: number;
    /** Extra box-shadow to layer for specular highlight simulation. */
    boxShadow?: string;
    /**
     * Blend mode for fill overlay. Framework-neutral string token (e.g.
     * "normal", "multiply"); bindings cast it to their own CSS type.
     */
    mixBlendMode?: string;
    /** Gradient overlay for specular/environment simulation. */
    backgroundImage?: string;
}
/**
 * Returns CSS overrides that approximate the given OOXML 3D material preset.
 * Returns an empty object for `undefined` or unrecognised values.
 */
export declare function getMaterialCssOverrides(material: MaterialPresetType | undefined): MaterialCssOverrides;
/**
 * Compute the lighting angle in CSS degrees based on camera rotation.
 * When the camera rotates right (rotateY < 0), the specular highlight
 * should shift left to remain consistent with the viewer's perspective.
 * Returns a gradient angle in CSS degrees (0 = upward, 90 = rightward).
 */
export declare function getLightAngleFromCamera(rotateX: number, rotateY: number): number;
/**
 * Map camera rotation to a gradient overlay for material simulation on the
 * front face of an extruded shape. The gradient direction adapts to the camera
 * rotation so the specular highlight appears to track the light source relative
 * to the viewer. Returns `undefined` for materials without a directional overlay.
 */
export declare function getMaterialGradientOverlay(material: string | undefined, rotateX: number, rotateY: number): string | undefined;
//# sourceMappingURL=visual-3d-materials.d.ts.map