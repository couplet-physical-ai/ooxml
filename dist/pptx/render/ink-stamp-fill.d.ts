/**
 * Close the gaps between the per-point stamps of a pressure or tilt stroke.
 *
 * Pressure circles and nib marks are drawn one per sample point, so a stroke whose samples sit
 * further apart than its own radius (a fast pen stroke, or ink reloaded from a part written with
 * few points) painted as a row of separate dots instead of a line. Inserting interpolated stamps
 * between neighbours keeps the body connected; every binding paints the same descriptor, so the
 * fix reaches all of them.
 *
 * @module render/ink-stamp-fill
 */
import type { PressureCircle } from './ink-rendering.js';
import type { NibMark } from './ink-tilt-nib.js';
/** Fill the gaps between neighbouring pressure circles. */
export declare function fillCircleGaps(circles: PressureCircle[]): PressureCircle[];
/** Fill the gaps between neighbouring nib marks, turning the nib the short way round. */
export declare function fillNibGaps(marks: NibMark[]): NibMark[];
//# sourceMappingURL=ink-stamp-fill.d.ts.map