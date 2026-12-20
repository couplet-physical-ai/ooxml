import type { PptxChartData, PptxElement } from 'ooxml-core/pptx';
import type { ChartViewModel, PlotLayout, ValueRange } from './chart-view-model.js';
export { aggregateByCategory, computeHistogramBins, scottBinCount, } from './chart-histogram-binning.js';
export type { HistogramBin } from './chart-histogram-binning.js';
export interface HistogramBar {
    x: number;
    y: number;
    w: number;
    h: number;
    fill: string;
    pointIndex?: number;
}
export declare function computeHistogramBars(values: ReadonlyArray<number>, catCount: number, layout: PlotLayout, range: ValueRange, seriesColorOverride: string | undefined, colorPalette: readonly string[] | undefined): HistogramBar[];
export declare function buildHistogramViewModel(element: PptxElement, chartData: PptxChartData, categoryLabels: ReadonlyArray<string>): ChartViewModel;
//# sourceMappingURL=chart-histogram.d.ts.map