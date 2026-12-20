import type { PptxChartData } from 'ooxml-core/pptx';
import type { PlotLayout, SupportedChartKind, SvgLine, SvgText, ValueRange } from './chart-view-model.js';
export interface CartesianHorizontalAxisPlan {
    catAxisStyle: 'bar' | 'line';
    sourceIndices: number[];
    xPositions?: number[];
    labels: SvgText[];
    tickMarks: SvgLine[];
    displayChartData: PptxChartData;
}
export declare function buildCartesianHorizontalAxis(chartData: PptxChartData, categoryLabels: ReadonlyArray<string>, layout: PlotLayout, kind: SupportedChartKind, primaryRange: ValueRange, secondaryRange?: ValueRange): CartesianHorizontalAxisPlan;
//# sourceMappingURL=chart-horizontal-axis.d.ts.map