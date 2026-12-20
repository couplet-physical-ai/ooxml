/**
 * The inspector's picture fields (PowerPoint's Format Picture > Picture):
 * the adjustments (brightness, contrast, saturation, transparency, black and
 * white threshold, grayscale) and the four crop insets, as field descriptors
 * every binding draws with its one generic renderer.
 *
 * The descriptors read a `PptxElement` and write a `Partial<PptxElement>`
 * (an `imageEffects` merged over the picture's own, or crop fractions), and a
 * non-picture reads neutral values and writes nothing. The compound picture
 * controls (artistic effects, duotone, colour wash, recolour, crop to shape,
 * replace and reset) stay native templates beside them.
 *
 * Transparency is shown the way PowerPoint shows it, inverted from the stored
 * opacity (`a:alphaModFix/@amt`, 100 = opaque). Zero transparency and a zero
 * threshold clear their effect instead of writing it: a threshold of 0 would
 * turn every pixel white. Crop insets are percentages of their edge, bounded
 * by the shared crop clamp (90%).
 *
 * @module render/inspector/picture-fields
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { InspectorSectionDescriptor } from './inspector-field-model.js';
export type PictureSection = InspectorSectionDescriptor<PptxElement, Partial<PptxElement>>;
/** Largest crop inset the fields offer, in percent (the shared crop clamp). */
export declare const MAX_PICTURE_CROP_PERCENT = 90;
/** The picture adjustments (untitled: each pane heads its picture card). */
export declare const PICTURE_ADJUSTMENT_SECTION: PictureSection;
/**
 * The four crop insets (untitled; a binding draws its Reset Crop and crop to
 * shape controls after them, and disables the section while the picture
 * cannot be cropped, `cropResetState`).
 */
export declare const PICTURE_CROP_SECTION: PictureSection;
/** The adjustments as a section list, what a generic renderer takes. */
export declare const PICTURE_ADJUSTMENT_SECTIONS: readonly PictureSection[];
/** The crop insets as a section list. */
export declare const PICTURE_CROP_SECTIONS: readonly PictureSection[];
//# sourceMappingURL=picture-fields.d.ts.map