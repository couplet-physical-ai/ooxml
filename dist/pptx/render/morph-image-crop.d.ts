/**
 * Morphing a picture's SOURCE CROP (`a:srcRect`) and fill-rect placement.
 *
 * PowerPoint's Format Picture > Size panel exposes "Scale Height" and "Scale
 * Width", but there is no scale attribute in OOXML: a picture scaled to 113%
 * is a picture whose frame is unchanged and whose `a:srcRect` crops ~11.5% of
 * the source away, so the surviving region is magnified into the same box. Two
 * slides that differ only in that scale therefore have byte-identical
 * `a:off`/`a:ext`, the same blip, and the same everything else the morph engine
 * compares - so the pair looked INERT, no animation was emitted for either
 * half, and the picture cut from one crop to the other in a single frame
 * instead of zooming (issue #148).
 *
 * The crop is rendered as a `transform` on the `<img>` inside the element's
 * frame (see `buildImageFitTransform`), so morphing it is a matter of animating
 * that node from the outgoing picture's transform to the incoming one's. Both
 * ends are padded to the same transform function list, so CSS interpolates them
 * function-by-function and the final frame is exactly the incoming element's
 * static style - nothing snaps when the plan is torn down.
 *
 * When the FRAME changes as well as the crop, two linear interpolations do not
 * compose to PowerPoint's reveal: the crop track there steps through the pair's
 * inset fractions (see `sampleImageCropMorphSteps`).
 *
 * @module render/morph-image-crop
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { MorphAnimationStyle, MorphPair } from './morph-types.js';
/**
 * Whether a matched pair's pictures show a DIFFERENT region of their source.
 *
 * This is a geometry change, not an appearance change: PowerPoint zooms
 * smoothly between the two crops rather than dissolving one into the other, so
 * callers must not route it through the crossfade path.
 */
export declare function morphImageCropChanged(fromElement: PptxElement, toElement: PptxElement): boolean;
export interface ImageCropMorphSample {
    /** Keyframe selector, in percent of the duration (0-100). */
    readonly percent: string;
    /** Eased progress this sample's insets were computed at (0-1). */
    readonly progress: number;
    /** The `<img>` transform at this sample. */
    readonly transform: string;
}
/**
 * The stepped crop track for a pair whose frame changes alongside its crop.
 *
 * Samples the pair's inset fractions at eased-time points and maps each through
 * the same inset maths the static renderer uses, so the crop fraction travels
 * linearly (as PowerPoint's does) while the keyframe PERCENTAGES carry
 * {@link MORPH_EASING}'s shape. Rendered with `linear` timing, because the
 * easing already lives in the percentages.
 */
export declare function sampleImageCropMorphSteps(fromElement: PptxElement, toElement: PptxElement): ImageCropMorphSample[];
/**
 * The INCOMING half of every pair whose picture crop changed.
 *
 * Keyed by the incoming element id and targeted at its `<img>`, matching the
 * FLIP model the rest of the engine uses: the incoming picture is rendered at
 * its final crop and started at the outgoing one's.
 *
 * @param pairs - Matched pairs.
 * @param durationMs - Animation duration in milliseconds.
 * @returns One descriptor per pair whose crop actually changed.
 */
export declare function generateImageCropMorphAnimations(pairs: MorphPair[], durationMs: number): MorphAnimationStyle[];
/**
 * The OUTGOING half: the same zoom on a ghost the overlay is painting.
 *
 * Restricted to the ghost set for the same reason the element-level ghosts are:
 * an outgoing shape the overlay does not paint has no node to animate, and
 * `buildMorphTransitionPlan` derives the overlay's element list from the
 * outgoing animations.
 *
 * @param pairs - Matched pairs.
 * @param durationMs - Animation duration in milliseconds.
 * @param ghostIds - Outgoing ids the overlay will paint; defaults to "all".
 * @returns One descriptor per painted ghost whose crop changed.
 */
export declare function generateImageCropGhostAnimations(pairs: MorphPair[], durationMs: number, ghostIds?: ReadonlySet<string>): MorphAnimationStyle[];
//# sourceMappingURL=morph-image-crop.d.ts.map