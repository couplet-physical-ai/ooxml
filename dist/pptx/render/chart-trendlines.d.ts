import type { PptxChartTrendline } from 'ooxml-core/pptx';
import type { PlotLayout, ValueRange } from './chart-helpers.js';
/** A single point on a computed trendline, in SVG pixel space. */
export interface TrendlinePoint {
    x: number;
    y: number;
}
interface ComputedTrend {
    points: TrendlinePoint[];
    equation: string;
    rSquared: number;
}
/**
 * Compute the polyline points (and equation / R-squared) for one trendline
 * over a series' values. Returns an empty point list when the type is
 * unsupported or the data is too sparse to fit.
 */
export declare function computeTrendlinePoints(trendline: PptxChartTrendline, values: number[], catCount: number, layout: PlotLayout, range: ValueRange, mode: 'line' | 'bar'): ComputedTrend;
export {};
//# sourceMappingURL=chart-trendlines.d.ts.map