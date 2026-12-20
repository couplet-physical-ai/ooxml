/**
 * Cubic-bezier arithmetic for the morph timing curves.
 *
 * CSS can only state a timing function per keyframe interval, while PowerPoint
 * drives every part of a morph (travel, resize, rotation, fill colour, and the
 * dissolve of unmatched shapes) from one eased progress value. These helpers
 * let a keyframe interval reproduce an exact slice of that one curve, so the
 * dissolve windows are stated in eased progress and still render with plain
 * CSS keyframes.
 */
/** Control points of a CSS `cubic-bezier(x1, y1, x2, y2)`. */
export type BezierPoints = readonly [number, number, number, number];
/** Progress along a CSS cubic-bezier easing at normalised time `t` (0..1). */
export declare function easedProgress(t: number, x1: number, y1: number, x2: number, y2: number): number;
/** The normalised time (0..1) at which the easing reaches `progress` (0..1). */
export declare function timeAtProgress(progress: number, points: BezierPoints): number;
/** A slice of an easing curve, ready to be one keyframe interval. */
export interface EasingSegment {
    /** Where the slice starts, in normalised time (0..1). */
    readonly startTime: number;
    /** Where the slice ends, in normalised time (0..1). */
    readonly endTime: number;
    /** The slice renormalised to a unit square, as a CSS timing function. */
    readonly easing: string;
}
/**
 * The part of `points` between eased progress `fromProgress` and `toProgress`,
 * as a keyframe interval and the CSS timing function that reproduces it.
 *
 * A property interpolated linearly from one keyframe to the next on this
 * timing function moves in exact proportion to the whole curve's progress, so
 * "linear in eased progress between a and b" becomes two keyframes and one
 * `animation-timing-function`. The slice of a cubic Bezier is itself a cubic
 * Bezier (de Casteljau), so nothing is approximated.
 */
export declare function easingSegment(points: BezierPoints, fromProgress: number, toProgress: number): EasingSegment;
//# sourceMappingURL=morph-easing.d.ts.map