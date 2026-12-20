import type { PptxChartData } from 'ooxml-core/pptx';
import type { PlotLayout, SvgLine, SvgText, ValueRange } from './chart-view-model.js';
export interface CartesianAxesResult {
    gridlines: SvgLine[];
    axisLabels: SvgText[];
    secondaryGridlines: SvgLine[] | undefined;
    secondaryAxisLabels: SvgText[] | undefined;
}
/** Build crossed primary and secondary value axes for a cartesian chart. */
export declare function buildCartesianAxes(chartData: PptxChartData, layout: PlotLayout, primaryRange: ValueRange, secondaryRange: ValueRange | undefined, categoryCount: number): CartesianAxesResult;
//# sourceMappingURL=chart-cartesian-axes.d.ts.map