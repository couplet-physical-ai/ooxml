/**
 * chart-overlays-trendline-fit.ts: per-series trendline point computation
 * (linear / exponential / logarithmic / power / polynomial / moving-average).
 * The fit itself is `fitChartTrendline` in `ooxml-core/chart`, in data space;
 * this module chooses the x values and maps the fitted samples to pixels.
 *
 * Excel fits a trendline against x = 1, 2, ..., n on a category chart (bar /
 * line / area): the category POSITION, never a 0-based array index. A scatter
 * chart has no categories at all; Excel fits against the series' own real
 * `c:xVal` data instead. Collapsing both cases to a bare 0-based index (the
 * previous behaviour here) shifted every category-chart fit by one unit and
 * made a scatter trendline ignore its own X axis entirely, fitting against
 * point ORDER instead of the X values a reader actually sees on the chart.
 *
 * Ported / adapted from:
 *   packages/react/src/viewer/utils/chart-trendlines.tsx (regression engine)
 *   packages/shared/src/render/chart-trendlines.ts (shared port)
 *
 * @module chart-overlays-trendline-fit
 */
import type { PptxChartSeries, PptxChartTrendline } from 'ooxml-core/pptx';
import type { PlotLayout, ValueRange } from './chart-view-model.js';
/**
 * Map a (possibly fractional / extrapolated) category index to an X pixel.
 * `mode === 'bar'` centres on category slots; `'line'` anchors at data points.
 * Mirrors `xToPixel` from chart-overlay-utils.ts (React) and the shared port.
 */
export declare function xToPixel(xVal: number, catCount: number, layout: PlotLayout, mode: 'line' | 'bar'): number;
export interface ComputedTrend {
    points: {
        x: number;
        y: number;
    }[];
    equation: string;
    rSquared: number;
}
/** A scatter chart's shared X-axis domain, matching `computeScatterDots`' own normalisation. */
export interface TrendlineXDomain {
    min: number;
    span: number;
}
/**
 * Compute the polyline points (and equation / R-squared) for one trendline
 * over a series. Returns empty points when the type is unsupported or data
 * is too sparse.
 *
 * @param xDomain  A scatter chart's X-axis domain (from `computeScatterXDomain`),
 *   present only when `series.xValues` should be used both for the fit AND for
 *   placing the drawn curve. Absent (category charts) fits against x = 1..n and
 *   places the curve via the existing 0-based `xToPixel` category convention.
 */
export declare function computeTrendlinePoints(trendline: PptxChartTrendline, series: PptxChartSeries, catCount: number, layout: PlotLayout, range: ValueRange, mode: 'line' | 'bar', xDomain?: TrendlineXDomain): ComputedTrend;
//# sourceMappingURL=chart-overlays-trendline-fit.d.ts.map