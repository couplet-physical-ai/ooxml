import type { SvgPath, SvgPolyline } from './chart-svg-primitives.js';
import type { LinePoint } from './chart-view-model-bars.js';
import type { PlotLayout } from './chart-view-model-types.js';
/** Vertical extent (pixel y) a series is clipped to. */
export interface PlotBand {
    top: number;
    bottom: number;
}
/** The plot area's vertical extent. */
export declare function plotBand(layout: Pick<PlotLayout, 'plotTop' | 'plotBottom'>): PlotBand;
/** Whether a point lies inside the band (edges included). */
export declare function insideBand(point: LinePoint, band: PlotBand): boolean;
/**
 * Split an open polyline into the runs that lie inside the band. A line that
 * leaves the plot and comes back yields one run per visible stretch, each
 * ending where it crosses the edge. A line wholly inside comes back as one
 * run with its own points; runs of fewer than two points are dropped.
 */
export declare function clipPolylineToBand(points: ReadonlyArray<LinePoint>, band: PlotBand): LinePoint[][];
/**
 * Clip a closed polygon (an area fill) to the band. A polygon wholly inside
 * comes back unchanged; one wholly outside comes back empty.
 */
export declare function clipPolygonToBand(polygon: ReadonlyArray<LinePoint>, band: PlotBand): LinePoint[];
/**
 * Centre of the visible part of the vertical span `y1`..`y2` (a stacked band
 * at one category), or `undefined` when none of it is inside the band.
 */
export declare function visibleSpanCentre(y1: number, y2: number, band: PlotBand): number | undefined;
/**
 * The stroke of one line series, clipped to the band: a polyline per visible
 * run, or one path for a `c:smooth` curve (flattened only when it has to be
 * cut). A line wholly inside the band gives exactly the primitive it always
 * did; one wholly outside gives none.
 */
export declare function clippedSeriesLine(points: ReadonlyArray<LinePoint>, smooth: boolean, style: Omit<SvgPolyline, 'kind' | 'points'>, band: PlotBand): Array<SvgPath | SvgPolyline>;
//# sourceMappingURL=chart-plot-clip.d.ts.map