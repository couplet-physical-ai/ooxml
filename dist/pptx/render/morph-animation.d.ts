/**
 * CSS keyframe generation for morph transitions.
 *
 * Generates per-element CSS keyframe animation data for matched and
 * unmatched elements, including fill colour interpolation, stroke
 * interpolation, and text morph animations.
 *
 * Pure: produces CSS keyframe strings only. DOM injection of the generated
 * keyframes (creating/removing `<style>` elements) is a binding concern and
 * stays in the consuming framework.
 *
 * @module render/morph-animation
 */
import type { PptxElement, PptxSlide } from 'ooxml-core/pptx';
import type { MorphViewSize } from './morph-flip-turn.js';
import type { MorphTextMeasure } from './morph-text-frame.js';
import type { MorphAnimationStyle, MorphMode, MorphPair } from './morph-types.js';
import type { ZOrderJourney } from './morph-z-order.js';
/**
 * Generate CSS keyframe properties for fill colour interpolation between two elements.
 * Returns an object with `from` and `to` background-color declarations, or null
 * if both elements lack fill or are identical.
 *
 * @param fromElement - The outgoing element.
 * @param toElement - The incoming element.
 * @returns Fill colour keyframe properties, or null if no interpolation is needed.
 */
export declare function buildColorInterpolationProps(fromElement: PptxElement, toElement: PptxElement): {
    fromBg: string;
    toBg: string;
} | null;
/**
 * Generate CSS keyframe properties for stroke interpolation between two elements.
 *
 * @param fromElement - The outgoing element.
 * @param toElement - The incoming element.
 * @returns Stroke colour and width keyframe properties, or null if no interpolation is needed.
 */
export declare function buildStrokeInterpolationProps(fromElement: PptxElement, toElement: PptxElement): {
    fromStroke: string;
    toStroke: string;
    fromWidth: number;
    toWidth: number;
} | null;
/**
 * Whether a matched pair needs a crossfade rather than a plain glide.
 *
 * PowerPoint's Morph dissolves a shape's appearance into its counterpart's
 * while it travels. Without this, a deck whose slides are near-duplicates (the
 * usual Morph authoring pattern: duplicate the slide, then restyle one shape)
 * appeared to have no transition at all, because every persisting shape was
 * painted in its FINAL state on frame 1 and only the handful of genuinely new
 * or departing shapes faded (issue #131).
 */
export declare function morphPairNeedsCrossfade(fromElement: PptxElement, toElement: PptxElement): boolean;
/**
 * Whether a matched pair is INERT: identical appearance, and neither moved,
 * resized, rotated nor flipped. Its ghost in the overlay is therefore a
 * pixel-perfect stand-in for the live element underneath.
 *
 * Most of a Morph deck is inert - the authoring pattern is to duplicate a slide
 * and restyle one thing, so 26 of 32 pairs on this deck's transitions are
 * untouched - which makes what we do with them the dominant visual effect.
 *
 * A picture's SOURCE CROP counts here even though it moves no box: PowerPoint's
 * "Scale Height"/"Scale Width" is an `a:srcRect` crop inside an unchanged frame,
 * so a picture rescaled between two slides compares equal on every other axis
 * and would otherwise be skipped entirely (issue #148). Its TRANSPARENCY
 * (`a:alphaModFix`) counts for the same reason: the same picture faded from
 * invisible to opaque between two slides is a staple of Morph authoring, and
 * treating it as inert held it at the old transparency until the overlay came
 * down, when it popped in (issue #141). A shape's SHADOW or GLOW counts too:
 * PowerPoint fades a shadow whose distance or blur changed in place (see
 * `morph-effect-carry`), where an inert pair showed the new one from frame 1.
 */
export declare function isInertMorphPair(fromElement: PptxElement, toElement: PptxElement): boolean;
/**
 * The outgoing shapes the transition overlay actually has to paint.
 *
 * The overlay is one flat layer ABOVE the live stage, so everything it paints
 * hides whatever the incoming slide is doing underneath - including the shapes
 * that only exist on the incoming slide and are dissolving IN. A ghost is
 * therefore only worth that cost when it shows something the live stage cannot:
 *
 * - a shape with **no counterpart** has nowhere else to be drawn;
 * - a pair whose **appearance changed** has to dissolve its old look away, and
 *   the live element underneath is already wearing the new one;
 * - a pair that merely moved (or did not move at all) is drawn identically by
 *   its live counterpart, which travels the very same path - the ghost is a
 *   duplicate, and an opaque one.
 *
 * The last kind is kept in exactly one case: when something painted BELOW it is
 * itself dissolving, whatever is left out of the overlay would be seen through
 * that dissolve instead of over it. That is the issue #131 case (a full-slide
 * backdrop crossfading between two photos, with the wheel drawn over it) and it
 * still gets a full set of ghosts. When the backdrop is UNCHANGED, as it is on
 * every jump into this deck's detail slides, nothing needs protecting and the
 * backdrop ghost is dropped - which is what stopped the incoming callouts from
 * appearing at all until the overlay was torn down (issue #144).
 *
 * @param outgoingElements - The outgoing slide, flattened, in document order.
 * @param pairs - The matched pairs; anything not in here has no counterpart.
 * @returns The ids of the outgoing elements to paint, in the same order.
 */
export declare function resolveMorphGhostIds(outgoingElements: PptxElement[], pairs: MorphPair[], incomingElements?: readonly PptxElement[]): Set<string>;
/**
 * Whether a crossfading pair's INCOMING half may fade in over its ghost.
 *
 * Fading both halves of a dissolve leaves the middle of the transition
 * part-transparent, so a solid object goes see-through and the background shows
 * through it - the reason the incoming half is otherwise pinned at its final
 * opacity. That only matters when the element actually paints a body: a text
 * box over `noFill` has nothing to hollow out, and pinning it means the new
 * wording is at full strength from frame 1 while the old dissolves off it,
 * which reads as the new text simply appearing rather than cross-dissolving.
 *
 * A GROUP owns no fill of its own, so the question has to be asked of its
 * children: the wheel deck's centre panel is a group around an opaque disc, and
 * fading it in while its ghost faded out turned the disc translucent for the
 * middle of every hub-to-topic morph.
 */
/**
 * Whether a matched pair's INCOMING half dissolves in rather than being painted
 * at full strength from the first frame.
 *
 * Exported because the overlay has to know: a half that dissolves in can be
 * lifted above a ghost that would otherwise hide it, and a half that is pinned
 * cannot (lifting that one turns its dissolve into a cut). See
 * `resolveMorphOverlayArrivals`.
 *
 * @param fromElement - The outgoing half of the pair.
 * @param toElement - The incoming half.
 * @param ghosted - Whether the overlay paints this pair's ghost at all.
 */
export declare function morphPairIncomingFadesIn(fromElement: PptxElement, toElement: PptxElement, ghosted?: boolean): boolean;
/**
 * Generate morph animation keyframes for matched element pairs.
 *
 * Produces CSS `@keyframes` blocks that animate position, size, rotation,
 * opacity, fill colour, and stroke between matched element states.
 *
 * @param pairs - Matched element pairs from the morph matching pass.
 * @param durationMs - Animation duration in milliseconds.
 * @param _mode - Morph granularity mode (reserved for future use in this function).
 * @param ghostIds - Outgoing ids the overlay will paint (see
 *   {@link resolveMorphGhostIds}). A pair whose ghost is NOT painted has no
 *   stand-in above it, so this half must stay visible. Defaults to "all", the
 *   behaviour before the ghost set existed.
 * @param zSwaps - Incoming id -> z-index journey for stacking-order swaps (see
 *   {@link computeZOrderSwaps}). The track rides the same shorthand.
 * @param measure - Text measurement for `resolveMorphTextAlignment`; defaults
 *   to a canvas.
 * @returns An array of animation style descriptors for each pair.
 */
export declare function generateMorphAnimations(pairs: MorphPair[], durationMs: number, mode?: MorphMode, ghostIds?: ReadonlySet<string>, zSwaps?: ReadonlyMap<string, ZOrderJourney>, measure?: MorphTextMeasure, view?: MorphViewSize): MorphAnimationStyle[];
/**
 * Generate the OUTGOING half of every matched pair.
 *
 * The returned animations target the outgoing element, which a binding paints
 * in its transition overlay above the live stage. Each ghost travels the same
 * path as its incoming counterpart - from its own geometry to the pair's final
 * geometry - so the overlay stays a faithful, moving copy of the outgoing
 * slide for the whole transition.
 *
 * A pair whose APPEARANCE changed fades to nothing on the way, dissolving into
 * the counterpart rendered underneath. A pair that only moved keeps its opacity
 * and simply lands on the incoming geometry, where the two are pixel-identical
 * and the overlay can be torn down without a visible seam. Emitting the second
 * kind matters because the overlay is a flat layer above the stage: a
 * full-slide background that IS crossfading would otherwise hide every
 * unchanged shape until it had faded, making them pop in mid-transition.
 *
 * Like every other morph animation, the frames are ELEMENT-LOCAL: they target
 * the node that carries the element's static transform, restate that transform
 * (see `generateMorphAnimations`), pivot on the element's own centre, and move
 * by centre deltas. A binding must therefore attach these to the outgoing
 * element's positioned container itself, never to a slide-sized wrapper.
 *
 * @param pairs - Matched pairs.
 * @param durationMs - Animation duration in milliseconds.
 * @param startIndex - Index offset for unique keyframe naming.
 * @param ghostIds - Outgoing ids the overlay will paint (see
 *   {@link resolveMorphGhostIds}); pairs outside it get no ghost. Defaults to
 *   "all", the behaviour before the ghost set existed.
 * @param mode - Morph granularity; only `object` carries text lines.
 * @param measure - Text measurement for `resolveMorphTextAlignment`.
 * @returns Ghost animation descriptors keyed by the OUTGOING element id.
 */
export declare function generateMorphGhostAnimations(pairs: MorphPair[], durationMs: number, startIndex: number, ghostIds?: ReadonlySet<string>, mode?: MorphMode, measure?: MorphTextMeasure, view?: MorphViewSize): MorphAnimationStyle[];
export { shortestRotationTarget } from './morph-rotation.js';
/**
 * Generate fade-out animations for elements that only exist on the outgoing slide.
 *
 * The shape dissolves over the first third of the morph's eased progress (the
 * first quarter of its time) rather than across the whole of it, and holds at
 * zero from there (see `MORPH_FADE_OUT_END_PROGRESS` for the frames that were
 * measured). Fading it over the full duration left it half-visible at the
 * midpoint, on top of an
 * incoming replacement that was itself half-visible, so the middle of every
 * morph read as a double exposure where PowerPoint shows a clean gap.
 *
 * Nothing scales: PowerPoint's dissolve keeps the box exactly where it is.
 *
 * A copy that another outgoing element stacks almost exactly on top of drops
 * out the moment the dissolve starts, while the copy above is still opaque
 * over it, so the pair dissolves away as one object (see
 * `morph-stacked-copies`).
 *
 * @param elements - Unmatched elements from the outgoing slide, in paint order.
 * @param durationMs - Animation duration in milliseconds.
 * @param startIndex - Index offset for unique keyframe naming.
 * @returns An array of fade-out animation style descriptors.
 */
export declare function generateUnmatchedFadeOutAnimations(elements: PptxElement[], durationMs: number, startIndex: number): MorphAnimationStyle[];
/**
 * Generate fade-in animations for elements that only exist on the incoming slide.
 *
 * The shape stays completely invisible until the morph's eased progress is two
 * thirds of the way (about {@link MORPH_FADE_IN_START_PERCENT}% of its time),
 * then dissolves in linearly in that progress, which decelerates hard into the
 * end. See `MORPH_FADE_IN_START_PROGRESS` for the frames that were measured.
 *
 * Nothing scales: PowerPoint's dissolve keeps the box exactly where it is.
 *
 * A copy that another incoming element stacks almost exactly on top of stays
 * hidden until the last frame, so the two dissolve in as one object (see
 * `morph-stacked-copies`).
 *
 * @param elements - Unmatched elements from the incoming slide, in paint order.
 * @param durationMs - Animation duration in milliseconds.
 * @param startIndex - Index offset for unique keyframe naming.
 * @returns An array of fade-in animation style descriptors.
 */
export declare function generateUnmatchedFadeInAnimations(elements: PptxElement[], durationMs: number, startIndex: number): MorphAnimationStyle[];
/**
 * Generate text morph animations for a matched element pair with text content.
 *
 * Produces per-token (word or character) CSS keyframes that animate
 * position, font size, color, and opacity of individual text units.
 *
 * @param pair - The matched element pair containing text.
 * @param durationMs - Animation duration in milliseconds.
 * @param mode - Whether to animate by "word" or "character".
 * @param pairIndex - Index of this pair for unique keyframe naming.
 * @returns An array of per-token animation style descriptors.
 */
export declare function generateTextMorphAnimations(pair: MorphPair, durationMs: number, mode: 'word' | 'character', pairIndex: number): MorphAnimationStyle[];
/**
 * Generate a complete morph transition animation set, including:
 * - Matched element morphs (position, size, rotation, opacity, color, stroke)
 * - Unmatched element fade-out / fade-in
 * - Optional text morph (word or character level)
 *
 * @param fromSlide - The outgoing slide.
 * @param toSlide - The incoming slide.
 * @param durationMs - Animation duration in milliseconds.
 * @param mode - Morph granularity: "object", "word", or "character".
 * @param zIndexBase - The z-index the live stage gives the incoming slide's
 *   first top-level element (see {@link computeZOrderSwaps}); a binding that
 *   paints master/layout shapes beneath the slide passes their count.
 * @param measure - Text measurement for carrying unchanged text lines (see
 *   `morph-text-frame`); defaults to a canvas.
 * @returns A complete array of animation style descriptors for the transition.
 */
export declare function generateFullMorphTransition(fromSlide: PptxSlide, toSlide: PptxSlide, durationMs: number, mode?: MorphMode, zIndexBase?: number, measure?: MorphTextMeasure, view?: MorphViewSize): MorphAnimationStyle[];
//# sourceMappingURL=morph-animation.d.ts.map