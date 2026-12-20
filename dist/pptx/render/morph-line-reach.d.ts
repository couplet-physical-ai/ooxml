/**
 * How far ahead of its eased progress PowerPoint's Morph grows a line's box.
 *
 * Measured on PowerPoint 16 (`CreateVideo`, 60 fps, 720p, Morph by object): a
 * straight or elbow connector's centre follows the eased progress `p` exactly,
 * but each extent (width, height) overshoots the linear blend of its two ends.
 * Per axis, with `lo`, `hi` the smaller and larger extent of the pair, `r = hi / lo`:
 *
 *   extent(p) = lerp(a0, a1, p) + |a1 - a0| * hi / (hi + lo) * G * p * (1 - p)
 *   G = (1 - exp(-3.2 (r - 1))) * coupling(x)
 *
 * so a grow AND a shrink are both larger than the straight blend mid-flight
 * (3x: +0.75 * |delta| * p(1-p), 4x: +0.80, 10x: +0.91). The ratio term is the
 * small-ratio fade: a 1.1x resize has no overshoot, 1.25x half of it, 1.4x 70%,
 * 2x 95% (measured at 1.1x to 2x, grow and shrink: the old law without it was 4 pt
 * off at 1.4x). `coupling` ties the resize to the centre's travel `d` along the same
 * axis, with `x = d / (|a1 - a0| / 2)` (`x = 1` is an end that stays put): `x^1.14`
 * while `x <= 1` (a box that grows in place about a fixed centre, `x = 0`, is exactly
 * linear), and `min(1, 1.1 / x^0.94)` beyond. Fitted to 43 synthetic cases: mean abs
 * error 1.5 pt where the straight blend was 40 pt.
 *
 * The law runs on the SIGNED extent along each slide axis, which makes it cover:
 *
 *  - rotated lines: PowerPoint blends the two ends' END POINTS (a pure rotation about
 *    a fixed centre shortens the chord mid-turn, as the blend of the end points does;
 *    a resize about a fixed centre has no overshoot), then the overshoot above applies
 *    to each slide axis' span with the centre travel taken per axis. That makes a
 *    line that turns while its centre moves 112 pt measure 306 long mid-turn (the bare
 *    chord is 272), as PowerPoint does. Two ends that share one rotation (a line that
 *    keeps its angle and resizes) overshoot along their own length instead, measured
 *    at 2x to within 1.4 pt;
 *  - an axis the two ends flip differently on: the extent passes through zero, and
 *    the overshoot is `hi * (r - 1) / (r - 1 + 0.56) * coupling(x)` (x from the
 *    magnitudes) towards the larger end, where `hi` is the larger magnitude
 *    (1.5x: 0.47, 2x: 0.65, 4x: 0.81 of `hi`; equal magnitudes: none).
 *
 * Freeform open paths and arcs were measured too and do NOT overshoot: their box
 * follows the plain linear blend (fraction of the resize done equals `p` to 0.01).
 *
 * Plain rectangles do not show it, so only lines and connectors use this.
 *
 * @module render/morph-line-reach
 */
import type { PptxElement } from 'ooxml-core/pptx';
/** The coupling of a resize to the centre's travel (`x` in half-deltas). */
export declare function reachCoupling(x: number): number;
/**
 * One axis' SIGNED extent overshoot at eased progress `p`: what PowerPoint adds to
 * the linear blend of the signed extents `s0` and `s1` (positive towards the larger
 * end's sign). `centreTravel` is the centre's absolute move along the axis.
 */
export declare function reachOffset(s0: number, s1: number, centreTravel: number, p: number): number;
/**
 * One axis' magnitude at eased progress `p`: the linear blend plus PowerPoint's
 * overshoot. `centreTravel` is the centre's absolute move along the axis.
 */
export declare function reachedExtent(a0: number, a1: number, centreTravel: number, p: number): number;
/**
 * What PowerPoint adds to the linearly blended end-to-end vector of a pair at `p`,
 * `[dx, dy]` on the slide axes. `allowRotation` is true for a straight line (its end
 * points are blended whatever the rotation and flips); an elbow or curved connector
 * whose box turns is blended on the box instead, and one that flips on an axis was
 * not measured either, so those get none.
 */
export declare function reachOffsets(from: PptxElement, to: PptxElement, p: number, allowRotation?: boolean): readonly [number, number];
/**
 * The factors by which a pair's linearly blended width and height are scaled at
 * `p` (1 when an axis has no overshoot), for the pair's unrotated, unflipped-alike
 * axes. Kept for callers that scale rather than offset.
 */
export declare function reachFactors(from: PptxElement, to: PptxElement, p: number): readonly [number, number];
//# sourceMappingURL=morph-line-reach.d.ts.map