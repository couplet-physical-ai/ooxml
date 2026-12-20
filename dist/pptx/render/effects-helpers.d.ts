/**
 * effects-helpers.ts: Pure (no framework) helpers for the effects panel.
 *
 * Readers extract effect values from a PptxElement (with sensible defaults),
 * and patch-builders produce shallow-merge-ready Partial<PptxElement> objects
 * for the binding's element-update path. Shared across React, Vue, and Angular.
 *
 * Outer/inner shadow are split into `effects-shadow-helpers.ts` to keep this
 * file under the 300-LOC budget; both are re-exported here so a consumer can
 * still import everything from one module.
 */
import type { PptxElement, ShapeStyle } from 'ooxml-core/pptx';
import type { InnerShadowState, OuterShadowState } from './effects-shadow-helpers.js';
export * from './effects-shadow-helpers.js';
/** Editable glow state. */
export interface GlowState {
    enabled: boolean;
    color: string;
    radius: number;
    opacity: number;
}
/** Editable reflection state. */
export interface ReflectionState {
    enabled: boolean;
    blurRadius: number;
    startOpacity: number;
    endOpacity: number;
    distance: number;
    direction: number;
}
/** Editable soft-edge (blur) state. */
export interface SoftEdgeState {
    enabled: boolean;
    radius: number;
}
/** All effect values collected for the panel. */
export interface EffectsState {
    outerShadow: OuterShadowState;
    innerShadow: InnerShadowState;
    glow: GlowState;
    reflection: ReflectionState;
    softEdge: SoftEdgeState;
}
/**
 * Extract the full EffectsState from an element's shapeStyle.
 * Falls back to disabled defaults when the element carries no effects or is not
 * a shape-property element.
 */
export declare function effectsStateOf(el: PptxElement): EffectsState;
export declare function glowStateOf(ss: ShapeStyle | undefined): GlowState;
export declare function reflectionStateOf(ss: ShapeStyle | undefined): ReflectionState;
export declare function softEdgeStateOf(ss: ShapeStyle | undefined): SoftEdgeState;
/** Enable glow with current or default values. */
export declare function enableGlowPatch(el: PptxElement, state: GlowState): Partial<PptxElement>;
/** Disable glow. */
export declare function disableGlowPatch(el: PptxElement): Partial<PptxElement>;
/** The shapeStyle fields of a glow state, clamped. */
export declare function glowStyle(state: GlowState): Partial<ShapeStyle>;
/** Update a single glow field. */
export declare function updateGlowPatch(el: PptxElement, changes: Partial<GlowState>): Partial<PptxElement>;
/** The shapeStyle fields of a reflection state, clamped. */
export declare function reflectionStyle(state: ReflectionState): Partial<ShapeStyle>;
/** Enable reflection with current or default values. */
export declare function enableReflectionPatch(el: PptxElement, state: ReflectionState): Partial<PptxElement>;
/** Disable reflection. */
export declare function disableReflectionPatch(el: PptxElement): Partial<PptxElement>;
/** Update a single reflection field. */
export declare function updateReflectionPatch(el: PptxElement, changes: Partial<ReflectionState>): Partial<PptxElement>;
/** Enable soft edge with the given radius. */
export declare function enableSoftEdgePatch(el: PptxElement, radius: number): Partial<PptxElement>;
/** Disable soft edge. */
export declare function disableSoftEdgePatch(el: PptxElement): Partial<PptxElement>;
//# sourceMappingURL=effects-helpers.d.ts.map