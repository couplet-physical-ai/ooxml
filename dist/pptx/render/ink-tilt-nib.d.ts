/**
 * Pen-tilt calligraphic nib rendering.
 *
 * A stylus or digitizer pen can report its tilt (how far it leans off
 * perpendicular, and which way) alongside position and pressure. This module
 * turns that per-point tilt data into "nib marks": ellipses widened
 * perpendicular to the pen's lean direction, approximating the look of a
 * chisel-tip calligraphy pen. It is the tilt counterpart of the plain
 * pressure-circle rendering in `./ink-rendering`.
 *
 * Framework-agnostic: only depends on `./ink-rendering`'s point/width types,
 * so every binding (React, Vue, Angular, Svelte, Vanilla) consumes one copy.
 *
 * @module ink-tilt-nib
 */
import type { PathPoint, PressureConfig } from './ink-rendering.js';
/** Decoded per-point pen-tilt lean, derived from a raw `(x, y)` tilt-offset vector pair. */
export interface TiltVectorChannels {
    /** Lean direction at each point, in radians. */
    angles: number[];
    /** Lean strength at each point, 0 (upright) to 1 (maximally leaned), normalised to this series' own peak. */
    magnitudes: number[];
}
/**
 * Derive per-point angle (radians) + magnitude (0-1, normalised against the
 * largest magnitude anywhere in `xs`/`ys`) from parallel tilt vector arrays,
 * or `undefined` when both arrays are empty.
 *
 * This is the Draw tool's own live-capture counterpart of
 * `pointsToTilt`/`tiltChannelsFromXY` in
 * `ooxml-core/src/drawingml/inkml/inkml-trace-decode.ts`, which decodes the
 * same convention from a loaded InkML file's `OTx`/`OTy` channels. The two
 * are intentionally NOT unified into one shared function: `shared` cannot
 * import a `core`-internal (non-public) utility, and this geometry is a
 * handful of lines with no framework or format dependency, so a documented,
 * cross-referenced mirror is cheaper than adding new public `core` API
 * surface for it. Any change to the normalisation convention (peak-relative
 * magnitude) must be made in both places.
 *
 * Units are irrelevant here (the maths is purely geometric): the Draw tool
 * calls this with `PointerEvent.tiltX`/`tiltY` degrees; the InkML reader
 * calls its own copy with arbitrary device units. Only the resulting radians
 * + normalised magnitude matter downstream.
 */
export declare function tiltChannelsFromVectors(xs: readonly number[], ys: readonly number[]): TiltVectorChannels | undefined;
/**
 * Configuration for tilt-driven "nib" rendering, extending {@link PressureConfig}
 * with how strongly tilt magnitude elongates the nib's wide axis.
 */
export interface NibMarkConfig extends PressureConfig {
    /**
     * How strongly tilt magnitude widens the perpendicular axis relative to
     * the base radius (0 disables elongation, 1 doubles it at full lean).
     * Default 0.6, chosen to be a visible but subtle chisel-nib look.
     */
    elongation?: number;
}
/**
 * One calligraphic nib mark: an ellipse whose wide axis sits perpendicular to
 * the pen's tilt-lean direction at that point, approximating a chisel-tip
 * nib. Degrades to a circle (`rPerp === rTilt`) wherever tilt magnitude is 0.
 */
export interface NibMark {
    cx: number;
    cy: number;
    /** Radius along the tilt-lean direction (the nib's narrow axis). */
    rTilt: number;
    /** Radius perpendicular to the tilt-lean direction (the nib's wide axis). */
    rPerp: number;
    /**
     * Rotation, in degrees, to apply to an SVG `<ellipse rx={rPerp} ry={rTilt}>`
     * (e.g. via `transform="rotate(rotationDeg cx cy)"`) so its wide axis
     * points perpendicular to the lean direction.
     */
    rotationDeg: number;
}
/**
 * Generate calligraphic nib marks for a set of path points, given per-point
 * (or interpolated) width, tilt-lean angle and tilt-lean magnitude data.
 *
 * This is the tilt counterpart of `generatePressureCircles`: instead of a
 * plain circle, each point becomes an ellipse widened perpendicular to the
 * pen's lean direction, the way a chisel-tip pen's mark widens depending on
 * which way it is held. A point with zero tilt magnitude renders as a plain
 * circle (`rPerp === rTilt`), so a stroke with a flat/upright tilt channel is
 * visually indistinguishable from the existing pressure-circle rendering.
 */
export declare function generateNibMarks(points: PathPoint[], widths: number[], tiltAngles: number[], tiltMagnitudes: number[], config: NibMarkConfig): NibMark[];
//# sourceMappingURL=ink-tilt-nib.d.ts.map