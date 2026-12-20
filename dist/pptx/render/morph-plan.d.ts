/**
 * Turn two slides into everything a binding needs to actually PLAY a morph
 * transition.
 *
 * `morph-animation` already produces the CSS, but as one flat list keyed by a
 * mix of outgoing- and incoming-slide element ids, which is not directly
 * usable by a view layer. This module partitions it the way a renderer
 * consumes it and states the contract the bindings share, so React / Vue /
 * Angular / Svelte / Vanilla do not each re-derive it.
 *
 * ## How a morph is composed
 *
 * PowerPoint's Morph is a FLIP animation, and the generated keyframes follow
 * that model:
 *
 * - A **matched pair** animates on the INCOMING element. It is rendered at its
 *   final geometry and the keyframes start it at the outgoing element's
 *   offset/scale/rotation, so it appears to glide into place. Hence
 *   {@link MorphTransitionPlan.incomingAnimations} is keyed by incoming id.
 *   When the pair's APPEARANCE also changed (fill, outline, picture, text) the
 *   incoming half fades in over a ghost of the outgoing half travelling the
 *   same path, so the two dissolve into each other instead of cutting.
 * - An element only on the **outgoing** slide fades out in place. It is not in
 *   the incoming slide at all, so the binding has to keep painting it for the
 *   duration: {@link MorphTransitionPlan.outgoingElements} is exactly that set,
 *   with its animations in {@link MorphTransitionPlan.outgoingAnimations}.
 * - An element only on the **incoming** slide fades in; also keyed by incoming
 *   id in `incomingAnimations`.
 *
 * A binding therefore: injects {@link MorphTransitionPlan.keyframesCss} once,
 * renders `outgoingElements` in an overlay above the slide, applies
 * `outgoingAnimations` to them and `incomingAnimations` to the real slide's
 * elements, then tears the overlay down after `durationMs`. It must also render
 * {@link MorphTransitionPlan.crossfadeGroups}, the pairs whose two halves are
 * both painted here and have to be blended additively to dissolve the way
 * PowerPoint does; their elements appear in no other list.
 *
 * @module render/morph-plan
 */
import type { PptxSlide } from 'ooxml-core/pptx';
import type { MorphPlanOptions, MorphTransitionPlan } from './morph-plan-types.js';
import type { MorphMode } from './morph-types.js';
export { buildMorphAnimationRules, buildMorphOutlineRules, buildMorphScopedCss, } from './morph-plan-css.js';
export type { MorphPlanOptions, MorphTransitionPlan } from './morph-plan-types.js';
/** Map a parsed `<p159:morph @option>` onto the engine's granularity mode. */
export declare function morphOptionToMode(option: string | undefined): MorphMode;
/**
 * Build the render plan for morphing `fromSlide` into `toSlide`.
 *
 * Returns `undefined` when there is nothing to morph (no matched pairs and
 * nothing to fade), so a caller can fall back to a plain transition.
 */
export declare function buildMorphTransitionPlan(fromSlide: PptxSlide | undefined, toSlide: PptxSlide | undefined, durationMs: number, mode?: MorphMode, options?: MorphPlanOptions): MorphTransitionPlan | undefined;
//# sourceMappingURL=morph-plan.d.ts.map