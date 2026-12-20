import type { SlideTransitionAnimations } from './slide-transition-types.js';
/**
 * `p:zoom/@dir` (`ST_TransitionInOutDirectionType`, default `out`).
 *
 * COM-verified against PowerPoint's own CreateVideo frames: PowerPoint opens
 * `<p:zoom/>` and `<p:zoom dir="out"/>` as `ppEffectBoxOut` and
 * `<p:zoom dir="in"/>` as `ppEffectBoxIn`, and neither SCALES a slide. Both
 * are a centred, slide-proportioned rectangle whose half-extent moves
 * linearly between 0 and the full slide, and only for HALF the duration
 * (measured at 1s and 2s, 62.5fps):
 *  - `out` (and no `@dir`): nothing moves for the first half, then the
 *    incoming slide is revealed through a box growing out from the centre,
 *    over the untouched outgoing slide.
 *  - `in`: during the first half the outgoing slide is cut down to a box
 *    shrinking into the centre, uncovering the untouched incoming slide; the
 *    second half just holds the incoming slide.
 */
export declare function resolveZoomTransition(direction: string | undefined, dur: string): SlideTransitionAnimations;
/**
 * `p:checker/@dir` (CT_OrientationTransition, horz/vert): the identical
 * construct blinds/comb/randomBar already honour via `resolveOrientation`.
 */
export declare function resolveCheckerTransition(direction: string | undefined, orient: string | undefined, dur: string): SlideTransitionAnimations;
//# sourceMappingURL=slide-transition-directional-shapes.d.ts.map