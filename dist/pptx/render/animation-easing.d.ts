/**
 * `animation-easing` - the single source of truth for how an animation's
 * speed profile becomes a CSS `animation-timing-function`.
 *
 * PowerPoint ground truth (measured with `Presentation.CreateVideo` on a Fly
 * In, 62.5 fps, sub-pixel RMS against the model below):
 *
 * - An effect with no `accel`/`decel` plays at constant speed (`linear`), not
 *   with CSS's default `ease`.
 * - `accel` is the fraction of the duration spent speeding up, `decel` the
 *   fraction spent slowing down, with constant speed in between. Each ramp's
 *   velocity follows a half-cosine (`(1 - cos(pi * s)) / 2`), not a straight
 *   line: a constant-acceleration (parabolic) ramp fit 5-17 px worse.
 *
 * The exact curve is emitted as a CSS `linear()` easing sampled densely inside
 * the ramps (the cruise segment is exactly linear, so it needs no stops). Where
 * the engine cannot parse `linear()`, a `cubic-bezier()` approximation is
 * used instead, because an unparseable timing function would invalidate the
 * whole `animation` shorthand and the step would not play at all.
 *
 * @module render/animation-easing
 */
import type { PptxAnimationTimingCurve } from 'ooxml-core/pptx';
/**
 * The timing curve an editor animation without an explicit `timingCurve`
 * plays with. The core writer saves an unset curve as `accel=0 decel=0`
 * (`timingCurveToAccelDecel(undefined)`), which PowerPoint plays linearly, so
 * the inspector must show, and preview must play, `linear` for it too.
 */
export declare const DEFAULT_ANIMATION_TIMING_CURVE: PptxAnimationTimingCurve;
/** Resolve an editor animation's effective timing curve (unset -> linear). */
export declare function effectiveTimingCurve(curve: PptxAnimationTimingCurve | undefined): PptxAnimationTimingCurve;
/**
 * Normalise raw `accel`/`decel` fractions: clamp each into 0..1 and, when they
 * sum past 1 (invalid per ECMA-376, which caps the sum at 100%), scale both
 * down proportionally so the ramps meet instead of overlapping.
 */
export declare function normalizeAccelDecel(accel: number | undefined, decel: number | undefined): {
    accel: number;
    decel: number;
};
/**
 * PowerPoint's animation progress (0..1) at normalised time `t` (0..1) for the
 * given `accel`/`decel` fractions: half-cosine speed-up over the first
 * `accel`, constant speed, half-cosine slow-down over the last `decel`.
 */
export declare function powerPointAccelDecelProgress(t: number, accel: number | undefined, decel: number | undefined): number;
/**
 * Whether the CSS engine understands `linear()` easing (Chrome 113, Firefox
 * 112, Safari 17.2). Outside a browser (tests, SSR) there is no engine to
 * reject it, so the exact form is assumed.
 */
export declare function supportsCssLinearEasing(): boolean;
/**
 * Map an effect's parsed `accel`/`decel` fractions to a CSS timing function.
 * Neither set (or both zero) is constant speed: `linear`.
 *
 * @param useLinearFunction - override the `linear()` support probe (tests).
 */
export declare function cssEasingForAccelDecel(accel: number | undefined, decel: number | undefined, useLinearFunction?: boolean): string;
/**
 * Map an editor {@link PptxAnimationTimingCurve} to a CSS timing function. An
 * unset (or unknown) curve is `linear`, matching what the core writer saves
 * for it and what PowerPoint then plays.
 */
export declare function cssEasingForTimingCurve(curve: PptxAnimationTimingCurve | undefined): string;
//# sourceMappingURL=animation-easing.d.ts.map