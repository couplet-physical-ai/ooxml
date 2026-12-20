import type { PptxChartAxisFormatting, PptxChartData } from 'ooxml-core/pptx';
import type { PlotLayout, SvgLine, SvgText } from './chart-view-model.js';
export { excelSerialToDate } from 'ooxml-core/chart';
export interface DateAxisPlan {
    sourceIndices: number[];
    xPositions: number[];
    labels: SvgText[];
    tickMarks: SvgLine[];
}
/** Build a continuous calendar scale for classic ChartML date categories. */
export declare function buildDateAxisPlan(chartData: PptxChartData, layout: PlotLayout, selectedAxis?: PptxChartAxisFormatting, axisY?: number): DateAxisPlan | undefined;
//# sourceMappingURL=chart-date-axis.d.ts.map