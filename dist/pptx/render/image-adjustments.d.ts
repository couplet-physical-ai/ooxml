/**
 * Pure (framework-agnostic) helpers for the image adjustments + crop inspector
 * panel. Readers extract current values from a PptxElement (falling back to
 * sensible defaults); patch-builders produce shallow-merge-ready
 * `Partial<PptxElement>` objects safe to pass to each binding's element-update
 * action. Mirrors the pattern used by `gradient-picker.ts` / `text-advanced.ts`.
 *
 * Scope: brightness/contrast/saturation (`PptxImageEffects`) and the four crop
 * insets (`PptxImageProperties.cropLeft/Top/Right/Bottom`). Other image effects
 * (duotone, artistic filters, alpha primitives) are out of scope for the
 * inspector's "highest-traffic" surface; see `image-effects.ts` for the full
 * read-side effect model.
 */
import type { PptxElement, PptxImageEffects } from 'ooxml-core/pptx';
/** The editable brightness/contrast/saturation state (each -100..100, 0 = neutral). */
export interface ImageAdjustmentsState {
    brightness: number;
    contrast: number;
    saturation: number;
}
/** Changes to apply to `imageEffects`, limited to the adjustment sliders. */
export type ImageAdjustmentsChanges = Partial<Pick<PptxImageEffects, 'brightness' | 'contrast' | 'saturation'>>;
/** Read the current brightness/contrast/saturation off an element (0 when unset). */
export declare function imageAdjustmentsStateOf(el: PptxElement): ImageAdjustmentsState;
/**
 * Build a Partial<PptxElement> that merges the given adjustment changes into
 * the element's existing `imageEffects` without dropping other effect fields.
 * No-op (returns `{}`) for non-image elements.
 */
export declare function imageAdjustmentsPatch(el: PptxElement, changes: ImageAdjustmentsChanges): Partial<PptxElement>;
/** The four crop insets as 0..1 fractions (0 = uncropped on that edge). */
export interface ImageCropState {
    cropLeft: number;
    cropTop: number;
    cropRight: number;
    cropBottom: number;
}
/** Changes to apply to the element's crop insets. */
export type ImageCropChanges = Partial<ImageCropState>;
/** Read the current crop insets off an element (0 on every edge when unset). */
export declare function imageCropStateOf(el: PptxElement): ImageCropState;
/**
 * Build a Partial<PptxElement> that merges the given crop-inset changes onto
 * the element. No-op (returns `{}`) for non-image elements.
 */
export declare function imageCropPatch(el: PptxElement, changes: ImageCropChanges): Partial<PptxElement>;
//# sourceMappingURL=image-adjustments.d.ts.map