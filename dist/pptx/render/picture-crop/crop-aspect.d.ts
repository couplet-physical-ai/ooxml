/**
 * Crop to Aspect Ratio, Fill and Fit: the three one-click crops under
 * PowerPoint's Picture Format > Crop dropdown.
 *
 * - Aspect ratio: the largest frame of that ratio that fits on the image,
 *   centred on it (the picture keeps its scale, the frame changes shape).
 * - Fill: the frame stays; the image is scaled, keeping its own proportions,
 *   until it covers the frame, centred, and the overflow is cropped.
 * - Fit: the frame stays; the image is scaled until all of it fits, centred,
 *   which pads the frame (negative `a:srcRect` insets).
 *
 * "The image's own proportions" are its natural pixel size when the binding
 * knows it (an `<img>`'s `naturalWidth/Height`), else the proportions it is
 * currently displayed at.
 *
 * @module render/picture-crop/crop-aspect
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { CropElementUpdate } from './crop-geometry.js';
/** Which heading an aspect preset sits under in the menu. */
export type CropAspectGroup = 'square' | 'portrait' | 'landscape';
/** One Crop to Aspect Ratio preset. */
export interface CropAspectPreset {
    /** Stable id, also the label shown ("16:9"). */
    id: string;
    ratioWidth: number;
    ratioHeight: number;
    group: CropAspectGroup;
}
/** PowerPoint's list, in its order. */
export declare const CROP_ASPECT_PRESETS: readonly CropAspectPreset[];
/** i18n keys for the three group headings. */
export declare const CROP_ASPECT_GROUP_LABEL_KEYS: Record<CropAspectGroup, string>;
/** Optional natural size of the bitmap, for Fill and Fit. */
export interface NaturalImageSize {
    width: number;
    height: number;
}
/** Crop `el` to `ratioWidth:ratioHeight`, centred on the image. */
export declare function cropToAspectRatio(el: PptxElement, ratioWidth: number, ratioHeight: number): CropElementUpdate;
/** Fill: scale the image to cover the frame, centred. */
export declare function cropFill(el: PptxElement, natural?: NaturalImageSize): CropElementUpdate;
/** Fit: scale the image to fit inside the frame, centred (pads the frame). */
export declare function cropFit(el: PptxElement, natural?: NaturalImageSize): CropElementUpdate;
//# sourceMappingURL=crop-aspect.d.ts.map