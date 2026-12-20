/**
 * `animation-motion-path-paced` - constant-speed travel along a sampled
 * motion path.
 *
 * `p:animMotion` moves at an even speed along the path's length (SMIL's
 * default `calcMode="paced"` for motion), not an even share of time per
 * sampled point. Measured on PowerPoint's Arc Up entrance (CreateVideo, a
 * 200 px square, 2 s): 1.3 s in, the eased progress is 0.85 and the shape
 * sits just past the end of the third of four curve segments, which ends at
 * 84% of the path's length but at 75% of its point count.
 *
 * Path coordinates are fractions of the slide's width (x) and height (y), so
 * the length is measured with x scaled by the slide aspect ratio.
 *
 * @module render/animation-motion-path-paced
 */
import type { MotionPoint } from './animation-motion-path.js';
/** Default slide aspect (16:9) when the caller does not know the real one. */
export declare const DEFAULT_SLIDE_ASPECT: number;
/** Cumulative length fraction (0..1) at each point; all zeros for a zero-length path. */
export declare function pacedFractions(points: ReadonlyArray<MotionPoint>, aspect?: number): number[];
/** The point `progress` (0..1) of the way along the path by length. */
export declare function pacedPointAt(points: ReadonlyArray<MotionPoint>, fractions: ReadonlyArray<number>, progress: number): MotionPoint;
//# sourceMappingURL=animation-motion-path-paced.d.ts.map