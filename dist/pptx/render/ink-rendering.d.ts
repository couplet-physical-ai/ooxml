/**
 * Ink rendering utilities for pressure-sensitive strokes and replay animation.
 *
 * Pressure sensitivity is approximated by splitting an SVG path into short
 * sub-segments, each rendered as a filled circle at that point's coordinates.
 * The radius of each circle varies according to the corresponding entry in the
 * `inkWidths` array. `C`/`Q` curve segments are sampled at multiple points
 * along the actual curve (De Casteljau evaluation at several `t` steps), not
 * just at their control points and endpoint, so pressure circles track a
 * tightly curved stroke instead of trailing it.
 *
 * Replay animation uses SVG `stroke-dasharray` / `stroke-dashoffset` to
 * progressively reveal each stroke with a sequential delay.
 *
 * Framework-agnostic: only imports core types, so every binding (React, Vue,
 * Angular) consumes one copy instead of duplicating the maths.
 *
 * @module ink-rendering
 */
import type { InkPptxElement, ContentPartInkStroke } from 'ooxml-core/pptx';
import type { InkReplayConfig } from './ink-replay-timeline.js';
/**
 * A 2D point extracted from an SVG path string.
 */
export interface PathPoint {
    x: number;
    y: number;
}
/**
 * Parse an SVG path `d` string and extract points that lie ON the path.
 *
 * Supports M/m, L/l, C/c, Q/q, Z/z commands. Straight `M`/`L` segments
 * contribute their single endpoint, same as before. Curved `C`/`Q` segments
 * are evaluated at several parametric `t` steps via De Casteljau's algorithm
 * (not just their control points and endpoint), with the sample count scaled
 * to the segment's control-polygon length, so a heavily curved stroke gets a
 * run of points that actually sit on the curve instead of cutting the corner
 * through its (off-curve) control points.
 */
export declare function extractPathPoints(d: string): PathPoint[];
/**
 * Configuration for pressure-sensitive rendering.
 */
export interface PressureConfig {
    /** Minimum radius for the thinnest point. Default 0.5. */
    minRadius?: number;
    /** Maximum radius for the widest point. Default is the stroke width. */
    maxRadius?: number;
    /** Base stroke width used as a scaling reference. */
    baseWidth: number;
}
/**
 * A circle representing a single pressure point on an ink stroke.
 */
export interface PressureCircle {
    cx: number;
    cy: number;
    r: number;
}
/**
 * Interpolate a width value for a point along the stroke path.
 *
 * Given an array of width samples, linearly interpolate the width
 * at `t` where `t` is the normalised position along the path (0 to 1).
 */
export declare function interpolateWidth(widths: number[], t: number): number;
/**
 * Generate pressure circles for a set of path points with per-point
 * width data.
 *
 * Each extracted point gets a circle whose radius reflects the
 * interpolated width at that position. When `widths` contains fewer
 * entries than `points`, values are interpolated linearly.
 */
export declare function generatePressureCircles(points: PathPoint[], widths: number[], config: PressureConfig): PressureCircle[];
/**
 * Determine whether an ink element has meaningful pressure data that
 * differs from uniform width (i.e., the widths array has variation).
 */
export declare function hasPressureVariation(widths: number[]): boolean;
/**
 * Convert per-point pressure values (0-1 range from PointerEvent.pressure)
 * to per-point width values suitable for {@link generatePressureCircles}.
 *
 * Each pressure value is scaled so that a pressure of 0 maps to
 * `baseWidth * minScale` and a pressure of 1 maps to
 * `baseWidth * maxScale`.
 *
 * @param pressures - Per-point pressure values in [0, 1].
 * @param baseWidth - The nominal stroke width.
 * @param minScale  - Width multiplier at zero pressure (default 0.3).
 * @param maxScale  - Width multiplier at full pressure (default 1.8).
 */
export declare function pressuresToWidths(pressures: number[], baseWidth: number, minScale?: number, maxScale?: number): number[];
/**
 * CSS properties for a single ink stroke's replay animation.
 */
export interface InkStrokeAnimationStyle {
    /** Estimated path length for stroke-dasharray. */
    pathLength: number;
    /** Animation delay for this stroke. */
    animationDelay: string;
    /** Animation duration for this stroke. */
    animationDuration: string;
    /** The CSS animation shorthand value. */
    animation: string;
    /** Initial stroke-dasharray value. */
    strokeDasharray: string;
    /** Initial stroke-dashoffset value. */
    strokeDashoffset: string;
}
/**
 * Estimate the length of an SVG path from its point list.
 *
 * This uses the simple Euclidean distance between consecutive points
 * as an approximation. For precise measurement, `SVGPathElement.getTotalLength()`
 * should be used, but this works well for animation setup.
 */
export declare function estimatePathLength(points: PathPoint[]): number;
/**
 * Name for the CSS @keyframes rule used by ink replay.
 */
export declare const INK_REPLAY_KEYFRAME_NAME = "pptx-ink-replay";
/**
 * CSS @keyframes definition for ink stroke replay.
 *
 * Uses `stroke-dashoffset` to progressively reveal the stroke
 * from its start to its end.
 */
export declare const INK_REPLAY_KEYFRAMES = "@keyframes pptx-ink-replay {\n  from { stroke-dashoffset: var(--ink-path-length); }\n  to { stroke-dashoffset: 0; }\n}";
/**
 * Generate animation style properties for a single ink stroke
 * in a replay sequence, using the fixed per-stroke cascade (no real timing
 * data). Callers with an element's or content part's full stroke list should
 * use {@link getInkReplayStyles} / {@link getContentPartReplayStyles} instead,
 * which use each stroke's own real timestamps when every stroke has one (see
 * `ink-replay-timeline.ts`'s `buildInkReplayTimeline`).
 *
 * @param strokeIndex - Zero-based index of the stroke in the sequence.
 * @param pathLength - Estimated or measured length of the stroke path.
 * @param config - Replay animation configuration.
 */
export declare function getInkStrokeReplayStyle(strokeIndex: number, pathLength: number, config?: InkReplayConfig): InkStrokeAnimationStyle;
/**
 * Compute replay animation styles for all strokes in an ink element.
 *
 * Returns an array with one entry per `inkPaths` item. Each entry contains
 * the CSS properties to apply to the corresponding `<path>`. Draw-tab ink has
 * no real per-point timestamp source (see `InkPptxElement`'s docs), so this
 * always uses the fixed per-stroke cascade via `buildInkReplayTimeline`'s
 * fallback.
 */
export declare function getInkReplayStyles(el: InkPptxElement, config?: InkReplayConfig): InkStrokeAnimationStyle[];
/**
 * Compute replay animation styles for content part ink strokes.
 *
 * When every stroke carries a real per-point timestamp (decoded from the
 * source InkML's `T` channel onto `ContentPartInkStroke.pointTimestamps`),
 * each stroke's reveal is timed from its own recorded duration and its offset
 * from the previous stroke's actual gap, via `buildInkReplayTimeline`, instead
 * of the fixed cascade every stroke used before real timing data existed.
 */
export declare function getContentPartReplayStyles(strokes: ContentPartInkStroke[], config?: InkReplayConfig): InkStrokeAnimationStyle[];
/**
 * Calculate the total duration of an ink replay animation in milliseconds,
 * using the fixed per-stroke cascade (this takes only a stroke count, so it
 * has no real timing data to reflect; see `getContentPartReplayStyles` for
 * the real-timestamp-aware per-stroke durations).
 *
 * @param strokeCount - Number of strokes in the element.
 * @param config - Replay animation configuration.
 */
export declare function getTotalReplayDuration(strokeCount: number, config?: InkReplayConfig): number;
/**
 * Resolve the effective opacity for an ink stroke path.
 *
 * Falls back to 1 if no opacity array is present or the index is out of range.
 * Clamps values to the [0, 1] range.
 */
export declare function resolveInkOpacity(opacities: number[] | undefined, index: number): number;
/**
 * Resolve the effective stroke color for an ink path.
 */
export declare function resolveInkColor(colors: string[] | undefined, index: number, fallback?: string): string;
/**
 * Resolve the effective stroke width for an ink path.
 */
export declare function resolveInkWidth(widths: number[] | undefined, index: number, fallback?: number): number;
//# sourceMappingURL=ink-rendering.d.ts.map