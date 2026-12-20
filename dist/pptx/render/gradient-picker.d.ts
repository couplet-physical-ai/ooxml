/**
 * Pure helpers for the gradient picker editor control, shared by every binding.
 *
 * Readers extract current gradient values from a PptxElement (falling back to
 * sensible defaults), and patch-builders produce shallow-merge-ready
 * `Partial<PptxElement>` objects safe to pass to each binding's element-update
 * action.
 *
 * No framework imports; every type is concrete or `unknown` + narrowed.
 */
import type { PptxElement, PptxThemeColorRef, ShapeStyle } from 'ooxml-core/pptx';
/** A single gradient stop, mirroring the ShapeStyle array item shape. */
export interface GradientStop {
    color: string;
    position: number;
    opacity?: number;
    /**
     * Theme colour identity for this stop, mirroring
     * `ShapeStyle.fillColorRef`. Set by a theme-swatch pick so the stop keeps
     * following the theme after a later theme change; cleared by a custom hex
     * pick, which has no theme identity.
     */
    colorRef?: PptxThemeColorRef;
}
/** The editable gradient state surfaced to the component. */
export interface GradientState {
    type: 'linear' | 'radial';
    /** Angle in degrees (only meaningful for linear). */
    angle: number;
    stops: GradientStop[];
}
/**
 * Extract the current GradientState from an element's shapeStyle.
 * Falls back to a two-stop linear gradient when no gradient is configured.
 */
export declare function gradientStateOf(el: PptxElement): GradientState;
/**
 * Extract a GradientState from a raw ShapeStyle, without needing the element.
 * Useful when the caller already holds the style reference.
 */
export declare function gradientStateFromStyle(ss: ShapeStyle | undefined): GradientState;
/** Whether the element currently has an active gradient fill. */
export declare function hasGradientFill(el: PptxElement): boolean;
/**
 * Build a Partial<PptxElement> that merges updated gradient state into the
 * element's existing shapeStyle. Activates fillMode = 'gradient' and preserves
 * all other shapeStyle fields.
 */
export declare function gradientStatePatch(el: PptxElement, state: GradientState): Partial<PptxElement>;
/**
 * Build a Partial<PptxElement> that adds a new stop to the existing gradient.
 * The new stop is inserted at `position` (0-100) with `color`.
 */
export declare function addGradientStopPatch(el: PptxElement, color: string, position: number): Partial<PptxElement>;
/**
 * Build a Partial<PptxElement> that removes the stop at `index` (only when
 * at least two stops would remain after removal).
 */
export declare function removeGradientStopPatch(el: PptxElement, index: number): Partial<PptxElement> | null;
/**
 * Build a Partial<PptxElement> that updates a single stop at `index`.
 */
export declare function updateGradientStopPatch(el: PptxElement, index: number, changes: Partial<GradientStop>): Partial<PptxElement>;
/** A default two-stop linear gradient (blue -> white), used when no gradient is configured yet. */
export declare function defaultGradientState(): GradientState;
//# sourceMappingURL=gradient-picker.d.ts.map