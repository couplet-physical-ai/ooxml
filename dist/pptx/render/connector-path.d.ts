/**
 * Pure, framework-agnostic connector-geometry helpers shared across bindings.
 *
 * Derives the full set of SVG rendering values for a connector `PptxElement`:
 * stroke style, flip-adjusted endpoints, bent/curved path data (with optional
 * obstacle-avoiding A* routing), and arrow `<marker>` shapes. No framework
 * imports; the actual `<svg>`/`<marker>`/`<path>` emission stays in each
 * binding's view layer.
 *
 * Connector-family classification (`connectorKind` / `ConnectorKind`) lives in
 * `connector-style.ts` and is re-used here rather than re-declared.
 */
import type { PptxElement } from 'ooxml-core/pptx';
import type { MarkerShape } from './connector-markers.js';
import type { RouterRect } from './connector-router.js';
export { CONNECTOR_HIT_MIN_WIDTH, connectorHitStrokeWidth } from './connector-hit-target.js';
export { markerPath, normalizeArrow } from './connector-markers.js';
export type { ArrowSize, MarkerShape } from './connector-markers.js';
export { buildDashArray, connectorSquareCapPath } from './connector-dash.js';
export type { DashSegment } from './connector-dash.js';
export { connectorAdjustmentFraction, connectorBendFraction } from './connector-elbow-geometry.js';
export type { ElbowSegments } from './connector-elbow-geometry.js';
/**
 * Optional obstacle-avoidance routing context for bent connectors. When
 * supplied with a non-empty obstacle list, a bent connector's elbow path is
 * replaced by an A* orthogonal route that detours around the obstacle rects
 * (absolute slide coordinates). Straight/curved connectors ignore this.
 */
export interface ConnectorRouting {
    obstacles: ReadonlyArray<RouterRect>;
    canvasWidth: number;
    canvasHeight: number;
}
/** All derived connector rendering values, computed from a `PptxElement`. */
export interface ConnectorGeometry {
    strokeWidth: number;
    strokeColor: string;
    strokeOpacity: number;
    dashArray: string | undefined;
    /** SVG `stroke-linecap`, derived from the connector's `a:ln/@cap`. */
    strokeLinecap: 'butt' | 'round' | 'square';
    /**
     * Perpendicular offsets (px) for each parallel strand of a compound
     * (double/triple) line. A single line yields `[0]`. Strands render the same
     * path/line translated vertically by each offset.
     */
    compoundOffsets: number[];
    /** Per-strand stroke widths, index-aligned with {@link compoundOffsets}. */
    compoundWidths: number[];
    /** SVG width (clamped to at least 1). */
    svgW: number;
    /** SVG height (clamped to at least 1). */
    svgH: number;
    x1: number;
    y1: number;
    x2: number;
    y2: number;
    /**
     * SVG `path` data for bent / curved connectors. `undefined` for straight
     * connectors, in which case the component renders a `<line>` from
     * `(x1,y1)` to `(x2,y2)` instead.
     */
    pathD: string | undefined;
    startMarkerId: string;
    endMarkerId: string;
    startMarker: MarkerShape | null;
    endMarker: MarkerShape | null;
    startMarkerRef: string | null;
    endMarkerRef: string | null;
    /**
     * `path` data for the invisible pointer target that runs along the stroke.
     * Always set: it is {@link pathD} for a bent/curved connector, and the
     * straight `(x1,y1) -> (x2,y2)` segment otherwise, so a binding can emit one
     * `<path>` for the hit target regardless of which shape it paints.
     */
    hitPathD: string;
    /** `stroke-width` for the hit target. See {@link connectorHitStrokeWidth}. */
    hitStrokeWidth: number;
    /** Inline `style` string for the wrapper `<div>`. */
    wrapperStyle: string;
    /**
     * A CSS `transform` that snaps a horizontal or vertical single-strand
     * straight line to the device grid like PowerPoint's export, or `undefined`
     * (see {@link connectorSnapTransform}). Apply it to the painted line only,
     * never to the hit target.
     */
    snapTransform: string | undefined;
}
/**
 * The device-grid snap for a straight connector that runs exactly horizontally
 * or vertically with one strand and no rotation: its stroke then fills whole
 * device pixels the way PowerPoint's export draws it, instead of straddling two
 * rows. `undefined` for anything else (bent, curved, diagonal, rotated or
 * compound lines), which PowerPoint anti-aliases as well.
 */
export declare function connectorSnapTransform(element: Pick<PptxElement, 'x' | 'y' | 'width' | 'height' | 'rotation'> & Partial<Pick<PptxElement, 'xEmu' | 'yEmu' | 'widthEmu' | 'heightEmu'>>, straight: boolean, strandCount: number, strokeWidth: number): string | undefined;
/**
 * Derive all rendering geometry for a connector element.
 *
 * This is a pure function: no side-effects, no framework imports. The component
 * calls this once per change-detection cycle inside a `computed()`.
 */
export declare function buildConnectorGeometry(element: PptxElement, zIndex: number, routing?: ConnectorRouting): ConnectorGeometry;
/**
 * Build the SVG `path` data for a bent or curved connector, or `undefined`
 * for straight connectors (which render as a `<line>`). Endpoints are already
 * flip-adjusted by the caller.
 *
 * PowerPoint's elbow connectors do not avoid obstacles (that A* routing is
 * applied separately by {@link buildConnectorGeometry} when a binding
 * supplies an obstacle list). These fallback helpers keep the stored
 * horizontal-first axis and preserve each preset's segment count and
 * adjustments. The main renderer delegates to core's normative preset path
 * evaluator in {@link buildConnectorGeometry}.
 *  - **bent**: orthogonal elbow polyline. `bentConnector2` is a single L-bend;
 *    `bentConnector3` is a 2-bend Z routed through one adjustment (`adj1`);
 *    `bentConnector4` is a 3-bend staircase (`adj1`, `adj2`); `bentConnector5`
 *    is a 4-bend staircase (`adj1`, `adj2`, `adj3`).
 *  - **curved**: fallback Bezier approximations for callers that build paths
 *    directly rather than through {@link buildConnectorGeometry}.
 *
 * `bend2`/`bend3` are optional so existing 6-argument call sites (which only
 * ever needed `bentConnector2/3` / `curvedConnector2/3`) keep compiling and
 * producing identical output; they default to the spec midpoint (`0.5`).
 */
export declare function buildConnectorPathD(shapeType: string | undefined, x1: number, y1: number, x2: number, y2: number, bend: number, bend2?: number, bend3?: number): string | undefined;
/**
 * The connector wrapper's CSS `transform` value: rotation only, never flip.
 *
 * A connector's `flipHorizontal`/`flipVertical` is already baked into its
 * endpoints (`buildConnectorGeometry`'s `x1/y1/x2/y2`, which swap per flip
 * flag), so re-applying the flip as a `scaleX(-1)`/`scaleY(-1)` on the
 * wrapper would cancel it back out. Every binding must build its wrapper
 * transform through this one function rather than the general-purpose
 * `getElementTransform` (which DOES include flip, for every other element
 * type) or the flip cancels silently; see CLAUDE.md Rule 2 and the G0 fix in
 * the OpenXML parity audit.
 */
export declare function connectorWrapperTransform(element: PptxElement): string | undefined;
/**
 * Build the inline `style` string for the connector wrapper `<div>`.
 * Position, size, z-index, rotation, opacity, and visibility.
 */
export declare function buildWrapperStyle(element: PptxElement, zIndex: number): string;
//# sourceMappingURL=connector-path.d.ts.map