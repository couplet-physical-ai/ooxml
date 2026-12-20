/**
 * effects-shadow-helpers.ts: Pure (no framework) outer/inner shadow helpers
 * for the effects panel.
 *
 * Split out of `effects-helpers.ts` (glow/reflection/soft-edge stay there) to
 * keep both files under this repo's 300-LOC-per-file budget; `EffectsState`
 * still composes both halves into one shape for the panel.
 */
import type { PptxElement, ShapeStyle } from 'ooxml-core/pptx';
/** Editable outer shadow state. */
export interface OuterShadowState {
    enabled: boolean;
    color: string;
    opacity: number;
    blur: number;
    /** Direction angle in degrees. */
    angle: number;
    /** Distance in px. */
    distance: number;
    /**
     * Whether the shadow rotates along with the shape (`a:outerShdw@rotWithShape`).
     * Defaults `true`, matching PowerPoint's own default when the attribute is
     * absent.
     */
    rotateWithShape: boolean;
}
/** Editable inner shadow state. */
export interface InnerShadowState {
    enabled: boolean;
    color: string;
    opacity: number;
    blur: number;
    offsetX: number;
    offsetY: number;
}
/** Extract the current outer-shadow state from a shapeStyle, with defaults. */
export declare function outerShadowStateOf(ss: ShapeStyle | undefined): OuterShadowState;
/** Extract the current inner-shadow state from a shapeStyle, with defaults. */
export declare function innerShadowStateOf(ss: ShapeStyle | undefined): InnerShadowState;
/** Enable outer shadow with current or default values. */
export declare function enableOuterShadowPatch(el: PptxElement, state: OuterShadowState): Partial<PptxElement>;
/** Disable outer shadow by setting transparent. */
export declare function disableOuterShadowPatch(el: PptxElement): Partial<PptxElement>;
/**
 * The shapeStyle fields of an outer-shadow state, clamped. Re-derives
 * offsetX/Y from angle+distance to keep the coordinate pair consistent.
 */
export declare function outerShadowStyle(state: OuterShadowState): Partial<ShapeStyle>;
/**
 * Update a single outer-shadow field. Re-derives offsetX/Y from angle+distance
 * when either is changed to keep the coordinate pair consistent.
 */
export declare function updateOuterShadowPatch(el: PptxElement, changes: Partial<OuterShadowState>): Partial<PptxElement>;
/** Enable inner shadow with current or default values. */
export declare function enableInnerShadowPatch(el: PptxElement, state: InnerShadowState): Partial<PptxElement>;
/** Disable inner shadow. */
export declare function disableInnerShadowPatch(el: PptxElement): Partial<PptxElement>;
/** The shapeStyle fields of an inner-shadow state, clamped. */
export declare function innerShadowStyle(state: InnerShadowState): Partial<ShapeStyle>;
/** Update a single inner-shadow field. */
export declare function updateInnerShadowPatch(el: PptxElement, changes: Partial<InnerShadowState>): Partial<PptxElement>;
//# sourceMappingURL=effects-shadow-helpers.d.ts.map