/**
 * Curve-segment sampling for `extractPathPoints` (`ink-rendering.ts`): given a
 * cubic or quadratic Bezier segment, produce a run of points that actually
 * lie ON the curve, spaced at equal ARC LENGTH rather than equal parametric
 * `t`.
 *
 * Placing samples at equal parametric `t` steps is NOT the same as placing
 * them at equal distances along the curve: an extreme curve (control points
 * bunched toward one end) moves much faster through space over one half of
 * `t` than the other, so equal-`t` samples land visibly closer together on
 * the slow-moving half. This is fixed by evaluating the curve at a fine,
 * fixed resolution to build a cumulative chord-length table (independent of
 * the final sample count, so the length ESTIMATE doesn't inherit the very
 * bias it exists to correct), then inverting that table to find the `t` for
 * each equally-spaced target arc length.
 *
 * Split out of `ink-rendering.ts` (which was already over this repo's 300-LOC
 * file-size guideline) so the reparametrization gets its own focused module.
 *
 * @module ink-curve-sampling
 */
import type { PathPoint } from './ink-rendering.js';
/** Append the interior + endpoint samples for a cubic curve segment starting at `current`. */
export declare function sampleCubicSegment(points: PathPoint[], current: PathPoint | undefined, p1: PathPoint, p2: PathPoint, end: PathPoint): PathPoint;
/** Append the interior + endpoint samples for a quadratic curve segment starting at `current`. */
export declare function sampleQuadSegment(points: PathPoint[], current: PathPoint | undefined, cp: PathPoint, end: PathPoint): PathPoint;
//# sourceMappingURL=ink-curve-sampling.d.ts.map