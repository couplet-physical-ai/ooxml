/**
 * `p14-transition-css-directional`  -  animation-descriptor resolvers for the
 * three p14 transitions whose direction/pattern previously had no effect on
 * playback (`vortex`, `ripple`, `glitter`), split out of `p14-transition-css`
 * to keep that module under the project's per-file LOC budget. See
 * `slide-transition-directional-fx` for the `@keyframes` these reference.
 *
 * @module render/p14-transition-css-directional
 */
import type { SlideTransitionAnimations } from './slide-transition-types.js';
/** `p14:vortex`: rotate + scale spiral, biased toward the authored `@dir`. */
export declare function getVortexAnimations(durationMs: number, direction: string | undefined, ease: string): SlideTransitionAnimations;
/**
 * `p14:ripple`: expanding-ring clip-path from the authored diagonal corner, or
 * the slide centre when `@dir` is absent (PowerPoint's "From Center" default,
 * COM-verified: no other cardinal/diagonal token exists for this type besides
 * the four `TRANSITION_VALID_DIRECTIONS` diagonals).
 */
export declare function getRippleAnimations(durationMs: number, direction: string | undefined, ease: string): SlideTransitionAnimations;
/**
 * `p14:glitter`: particle dissolve, biased by `@dir` and varied by
 * `@pattern` (`diamond` default vs `hexagon`, COM-verified two-value set).
 */
export declare function getGlitterAnimations(durationMs: number, direction: string | undefined, pattern: string | undefined, ease: string): SlideTransitionAnimations;
//# sourceMappingURL=p14-transition-css-directional.d.ts.map