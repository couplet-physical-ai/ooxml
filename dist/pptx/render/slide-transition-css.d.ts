/**
 * `slide-transition-css`  -  pure mapping from a {@link PptxSlideTransition}
 * (type + duration + direction/orientation) to the CSS `animation` shorthand
 * pieces used by each binding's presentation-mode transition overlay during a
 * slide change.
 *
 * Consolidates the React `transition-resolver` / `transition-helpers` /
 * `transition-keyframes` trio, the Vue `slide-transition-css`, and the Angular
 * `transition-helpers` into one framework-agnostic module:
 *
 *  - {@link getSlideTransitionAnimations} resolves a transition to the
 *    `animation` shorthand strings for the outgoing (old) and incoming (new)
 *    slide layers, plus whether the outgoing layer sits on top.
 *  - the `@keyframes` referenced live in `slide-transition-keyframes`
 *    (`SLIDE_TRANSITION_KEYFRAMES`), injected once via a `<style>` element.
 *
 * Superset note: the exotic / 3-D transition family (`pan`/`gallery`/
 * `conveyor`/`reveal`/`doors`/`switch`/`flythrough`/`ferris`/`prism`/`ripple`/
 * `honeycomb`/`glitter`/`shred`/`flash`/`vortex`/`warp`/`wheelReverse`/`window`)
 * is rendered faithfully by delegating to {@link getP14TransitionAnimations}
 * (its `@keyframes` live in `p14-transition-keyframes` and are folded into
 * `SLIDE_TRANSITION_KEYFRAMES`). The newer Office 2013+ (p15) cinematic family
 * (`cube`/`box`/`flip`/`rotate`/`orbit`/`fallOver`/`drape`/`curtains`/`wind`/
 * `prestige`/`fracture`/`crush`/`peelOff`/`pageCurlSingle`/`pageCurlDouble`/
 * `airplane`/`origami`) is likewise rendered faithfully via
 * {@link getCinematicTransitionAnimations} (its `@keyframes` live in
 * `slide-transition-cinematic` as `CINEMATIC_TRANSITION_KEYFRAMES`). Only truly
 * unknown types fall back to a symmetrical cross-fade.
 *
 * Everything here is pure and unit-testable: no framework imports, no DOM.
 *
 * @module render/slide-transition-css
 */
import type { PptxSlideTransition, PptxTransitionType } from 'ooxml-core/pptx';
import type { SlideTransitionAnimations } from './slide-transition-types.js';
/**
 * Map a {@link PptxTransitionType} (+ duration/direction/orient/spokes) to the
 * concrete CSS `animation` descriptors for the outgoing and incoming layers.
 *
 * Unknown types fall back to a symmetrical cross-fade.
 */
export declare function getSlideTransitionAnimations(type: PptxTransitionType, durationMs: number, direction: string | undefined, orient?: string | undefined, spokes?: number | undefined, pattern?: string | undefined): SlideTransitionAnimations;
/**
 * Convenience wrapper that reads everything off a {@link PptxSlideTransition},
 * applying the React/Vue default duration when none is set. `none`/`cut` and a
 * transition with an explicit zero duration resolve to {@link INSTANT}.
 */
export declare function resolveSlideTransition(transition: PptxSlideTransition | undefined): SlideTransitionAnimations;
/**
 * The effective duration (ms) for a transition under the React/Vue policy  -  the
 * configured `durationMs`, or {@link DEFAULT_TRANSITION_DURATION_MS} when
 * unset/invalid. `none`/`cut` resolve to `0` (instant).
 */
export declare function resolveTransitionDurationMs(transition: PptxSlideTransition | undefined): number;
//# sourceMappingURL=slide-transition-css.d.ts.map