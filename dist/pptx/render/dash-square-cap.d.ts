/**
 * Where PowerPoint puts the ends of a DASHED line with square caps.
 *
 * Measured on its own 1280x720 exports (0.75 pt to 9 pt, all ten presets): a
 * square cap is applied to the line, not to every dash. The interior dashes
 * are the flat dashes of the pattern; the FIRST dash reaches back past the
 * start of the line by half the pen width, and the LAST one reaches past the
 * end by half the pen width when the line ends inside a dash (a line that ends
 * in a gap gains nothing). SVG's own `square` cap would lengthen every dash, so
 * a dashed square line is stroked with `butt` caps (`svgLineCap(cap, true)`)
 * and these two overshoots are drawn as extra sub-paths: a dash pattern
 * restarts at every sub-path, and each sub-path here is shorter than the
 * pattern's first dash, so it is painted solid.
 *
 * Only a single sub-path of absolute `M`/`L` (a straight line or a polyline,
 * which covers straight and bent connectors and the line presets) is
 * rewritten; curves, closed outlines and anything else come back unchanged.
 *
 * Pure and framework-agnostic.
 *
 * @module render/dash-square-cap
 */
import type { DashSegmentInput } from './dash-pattern.js';
/**
 * The path data of a dashed square-cap line with PowerPoint's overshoot at its
 * two ends (see the module comment), or `d` unchanged when it does not apply.
 *
 * @param d           Absolute `M`/`L` path data of one open sub-path.
 * @param strokeWidth The authored stroke width in px.
 * @param dashType    The `a:prstDash` token (`custom` with `customSegments`).
 * @param lineCap     `a:ln/@cap`; anything but `sq` returns `d`.
 */
export declare function squareCapDashedPathData(d: string, strokeWidth: number, dashType: string | undefined, lineCap: string | undefined, customSegments?: ReadonlyArray<DashSegmentInput>): string;
//# sourceMappingURL=dash-square-cap.d.ts.map