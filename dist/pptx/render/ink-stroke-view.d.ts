import type { PressureCircle } from './ink-rendering.js';
/**
 * The single per-stroke rendering decision shared by both freehand ink
 * representations this project has (a Draw-tab `InkPptxElement` and a loaded
 * `p:contentPart`'s `ContentPartInkStroke`): given one stroke's path, style,
 * and optional pressure/tilt data, decide whether it paints as a plain
 * constant-width path, pressure-sensitive circles, or tilt-driven calligraphic
 * nib marks.
 *
 * Lifted out of `content-part-strokes.ts` (which used to inline this exact
 * logic) when `ink-group-strokes.ts` needed the identical decision for
 * `InkPptxElement`; every binding's ink renderer had been hand-rolling its own
 * (subtly drifted) copy of the pressure-circle half of this already.
 *
 * @module render/ink-stroke-view
 */
import type { NibMark } from './ink-tilt-nib.js';
/** Everything one stroke needs to decide its render mode. */
export interface InkStrokeViewInput {
    path: string;
    color: string;
    width: number;
    opacity: number;
    /** Per-point pressure (0-1); rendered as variable-width circles when it varies. */
    pressures?: number[];
    /**
     * Legacy per-point WIDTH values (already in the same units as `width`, not
     * a 0-1 pressure reading) for older authored data that predates the
     * `pressures` channel. Used only when `pressures` itself has no usable
     * variation.
     */
    legacyPointWidths?: number[];
    /** Per-point pen-tilt lean direction (radians); pairs with `tiltMagnitudes`. */
    tiltAngles?: number[];
    /** Per-point pen-tilt lean strength (0 upright, 1 maximally leaned). */
    tiltMagnitudes?: number[];
    /**
     * Whether this stroke was drawn with the highlighter tool, when the source
     * data records an explicit tool (Draw-tab `InkPptxElement.inkTool`). Left
     * `undefined` for a loaded `p:contentPart` stroke, which carries no such
     * flag: {@link buildInkStrokeView} then falls back to the opacity heuristic
     * (see {@link HIGHLIGHTER_OPACITY_CEILING}).
     */
    isHighlighter?: boolean;
}
/** One rendered stroke: a constant-width path, pressure circles, or tilt nib marks. */
export interface InkStrokeView {
    d: string;
    color: string;
    width: number;
    opacity: number;
    /** Per-point pressure circles; `null` renders the plain path. Mutually exclusive with `nibMarks`. */
    circles: PressureCircle[] | null;
    /**
     * Per-point calligraphic nib marks, built from the stroke's tilt channels;
     * `null` when the stroke declared no (or all-zero) tilt data, in which
     * case `circles` (or the plain path) renders as before this feature
     * existed.
     */
    nibMarks: NibMark[] | null;
    /**
     * CSS `mix-blend-mode` this stroke should paint with: `'multiply'` for a
     * highlighter-style stroke, so overlapping highlighter strokes darken
     * where they cross (and a highlighter stroke darkens whatever slide
     * content sits underneath it) the way a real highlighter pen does, instead
     * of plain alpha compositing. `'normal'` for every other stroke. A binding
     * applies this as an inline `mix-blend-mode` style on the stroke's own
     * `<path>`/`<g>` (not on the element's outer `<svg>`): setting it on the
     * container instead would blend the whole element's already-composited
     * output against the backdrop as one unit, so strokes sharing that
     * container would still alpha-composite (not multiply) against each
     * other.
     */
    blendMode: 'normal' | 'multiply';
}
/** Decide a stroke's render mode: plain path, pressure circles, or tilt nib marks. */
export declare function buildInkStrokeView(input: InkStrokeViewInput): InkStrokeView;
//# sourceMappingURL=ink-stroke-view.d.ts.map