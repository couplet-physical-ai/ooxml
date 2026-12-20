/**
 * Picture transparency (`a:blip/a:alphaModFix`) across a morph.
 *
 * A common Morph authoring trick fades a picture in or out by putting the SAME
 * picture on both slides and changing only its Transparency: `alphaModFix
 * amt="0"` on one slide, no `amt` (fully opaque) on the next. PowerPoint
 * tweens that transparency over the morph. The engine compared pictures by
 * geometry and image path only, so the pair read as INERT: its ghost was
 * painted statically at the outgoing transparency, the incoming half was held
 * invisible beneath it, and the picture changed in one frame when the overlay
 * came down (issue #141 - a full-slide backdrop popping in at the end of the
 * morph).
 *
 * The transparency is painted as CSS `opacity` on the picture's `<img>` (see
 * `getImageEffectsOpacity`), never on its container, so the tween rides the
 * same `<img>` channel as a crop change (`morph-image-crop`) and composes with
 * whatever the container's own journey does.
 *
 * @module render/morph-image-alpha
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { MorphAnimationStyle, MorphPair } from './morph-types.js';
/**
 * Whether a matched pair's picture transparency differs between the slides.
 * Only pictures carry `alphaModFix`, so any other pair compares equal.
 */
export declare function morphImageAlphaChanged(fromElement: PptxElement, toElement: PptxElement): boolean;
/**
 * The INCOMING half of every pair whose picture transparency changed, keyed by
 * the incoming element id and targeted at its `<img>`: it is rendered at its
 * final transparency and started at the outgoing one's.
 *
 * @param pairs - Matched pairs.
 * @param durationMs - Animation duration in milliseconds.
 * @returns One descriptor per pair whose transparency actually changed.
 */
export declare function generateImageAlphaMorphAnimations(pairs: MorphPair[], durationMs: number): MorphAnimationStyle[];
/**
 * The OUTGOING half: the same tween on a ghost the overlay is painting, so a
 * ghost travelling above its counterpart ends at the transparency the live
 * element is left at and the overlay comes down without a seam.
 *
 * @param pairs - Matched pairs.
 * @param durationMs - Animation duration in milliseconds.
 * @param ghostIds - Outgoing ids the overlay will paint; defaults to "all".
 * @returns One descriptor per painted ghost whose transparency changed.
 */
export declare function generateImageAlphaGhostAnimations(pairs: MorphPair[], durationMs: number, ghostIds?: ReadonlySet<string>): MorphAnimationStyle[];
//# sourceMappingURL=morph-image-alpha.d.ts.map