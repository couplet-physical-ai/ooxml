/**
 * Pure, framework-agnostic helpers for freehand ink drawing, shared by every
 * binding. No framework imports, so these can be unit-tested without TestBed.
 */
import type { InkPptxElement } from 'ooxml-core/pptx';
/** A 2D point in stage-local coordinates. */
export interface InkPoint {
    x: number;
    y: number;
    /**
     * Pointer pressure at this point, from `PointerEvent.pressure` (0..1).
     * Optional: a binding that has not wired pressure capture simply omits
     * it, and {@link strokeToInkElement} falls back to
     * {@link DEFAULT_POINTER_PRESSURE}, the constant value mice and other
     * non-pressure-aware devices report, which reads as "no real pressure
     * data".
     */
    pressure?: number;
    /**
     * Pen-tilt lean, in degrees, from `PointerEvent.tiltX`/`tiltY` on
     * supporting hardware (a mouse, or a stylus with no tilt sensor, reports a
     * constant 0). Optional and always captured as a pair: a binding that has
     * not wired tilt capture simply omits both, and {@link strokeToInkElement}
     * treats a constant `(0, 0)` reading the same way it treats a constant
     * pressure, i.e. as "no real tilt data" rather than authoring a channel
     * for it.
     */
    tiltX?: number;
    tiltY?: number;
    timestamp?: number;
    pencil?: boolean;
}
/**
 * Minimal shape of the browser `PointerEvent` fields {@link pointFromPointerEvent}
 * reads. Kept duck-typed (not `PointerEvent` itself) so this module has no DOM
 * lib dependency and is trivially unit-testable with a plain object.
 */
export interface PointerEventLike {
    pressure?: number;
    tiltX?: number;
    tiltY?: number;
    timeStamp?: number;
    target?: EventTarget | null;
}
export declare const MAX_DRAW_POINTS = 4096;
export declare function setDrawPencil(stage: Element, active: boolean): void;
export declare function drawInkOpacity(tool: StrokeToInkElementOpts['tool'], point: InkPoint | undefined): number;
export declare function setDrawRulerProjection(stage: Element, project?: (point: InkPoint) => InkPoint): void;
/**
 * Attach a pointer event's pressure and tilt reading to an already
 * stage-mapped `{x, y}` position, producing the {@link InkPoint} every
 * binding's Draw-tab pointerdown/pointermove handler feeds into
 * {@link strokeToInkElement} (directly, or via an accumulated points array).
 *
 * Each binding computes `{x, y}` differently (its own stage rect + zoom
 * scale), which is why this only takes the already-local position rather than
 * a raw client-coordinate event; extracting `pressure`/`tiltX`/`tiltY`
 * verbatim onto that point is the one part every binding must do identically,
 * so it lives here instead of being re-typed out five times.
 */
export declare function pointFromPointerEvent(x: number, y: number, event: PointerEventLike): InkPoint;
/**
 * `PointerEvent.pressure` reported by a mouse (or any device with no real
 * pressure sensor) while a button is held: a constant 0.5. Used as the
 * fallback for points a binding captured without a `pressure` field, and as
 * the baseline {@link strokeToInkElement} compares against to decide whether
 * a stroke carries genuine stylus pressure variation.
 */
export declare const DEFAULT_POINTER_PRESSURE = 0.5;
/**
 * Whether a stroke's raw per-point `(tiltX, tiltY)` readings carry any
 * genuine lean, i.e. at least one point differs from the constant `(0, 0)`
 * every mouse (and any stylus with no tilt sensor) reports.
 *
 * Unlike {@link hasPressureVariation}, this is NOT a "does it vary across
 * points" test: a flat pen held at a constant lean the whole stroke still has
 * real tilt data (every point non-zero), so it must still author the
 * channel. `(0, 0)` specifically is the "not captured" baseline, the same
 * role {@link DEFAULT_POINTER_PRESSURE} plays for pressure.
 */
export declare function hasTiltData(tiltXs: readonly number[], tiltYs: readonly number[]): boolean;
/**
 * Convert an array of points into an SVG path `d` attribute string.
 * - 0 points -> `''`
 * - 1 point  -> `'M x y'`
 * - N points -> `'M x0 y0 L x1 y1 L x2 y2 ...'`
 */
export declare function pointsToSvgPathD(points: InkPoint[]): string;
/** Options for {@link strokeToInkElement}. */
export interface StrokeToInkElementOpts {
    points: InkPoint[];
    color: string;
    width: number;
    tool: 'pen' | 'highlighter' | 'freeform';
}
/**
 * Convert a completed stroke (raw stage-coordinate points) into an
 * `InkPptxElement`.
 *
 * - Returns `null` when fewer than 2 points were captured (single tap).
 * - Computes the bounding box of all points, pads it by `width` px, and
 *   translates point coordinates to be relative to the bounding box origin.
 * - `freeform` is treated identically to `pen` (stored as inkTool: 'pen').
 * - `highlighter` gets `inkOpacities: [0.4]`; pen/freeform get `[1]`.
 * - When at least two points carry a `pressure` reading that actually varies
 *   (mirroring {@link DEFAULT_POINTER_PRESSURE}'s "no real data" baseline),
 *   the per-point pressure channel is attached as `inkPointPressures: [[...]]`
 *   so every binding's shared ink renderer (`ink-rendering.ts`) draws the
 *   stroke at variable width, identically to a stroke authored in React.
 * - When any point carries a genuinely non-zero `tiltX`/`tiltY` reading, the
 *   raw per-point tilt channel is attached as `inkPointTiltX`/`inkPointTiltY`
 *   so every binding's shared ink renderer (`ink-group-strokes.ts`) draws the
 *   calligraphic nib lean, and the core save pipeline authors it as InkML
 *   `OTx`/`OTy`.
 */
export declare function strokeToInkElement(opts: StrokeToInkElementOpts): InkPptxElement | null;
//# sourceMappingURL=ink-drawing.d.ts.map