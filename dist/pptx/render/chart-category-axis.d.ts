import type { PptxChartAxisFormatting, PptxChartData } from 'ooxml-core/pptx';
import type { PlotLayout, SvgLine, SvgText } from './chart-view-model.js';
export { categoryX } from './chart-category-position.js';
export interface CategoryAxisPlan {
    axis: PptxChartAxisFormatting | undefined;
    sourceIndices: number[];
    labels: SvgText[];
    tickMarks: SvgLine[];
}
/**
 * One horizontal-axis tick mark (a short vertical stroke at `x`, straddling
 * `y` per `placement`). Exported for `chart-scatter-x-axis.ts`, a scatter/
 * bubble chart's X axis being a real value axis rather than this module's own
 * category-slot axis, but wanting the identical tick-mark geometry.
 */
export declare function tickLine(x: number, y: number, placement: PptxChartAxisFormatting['majorTickMark'], topAxis: boolean, length: number, axis: PptxChartAxisFormatting): SvgLine | undefined;
/** Build category order, labels, and explicit tick marks from the primary category/date axis. */
export declare function buildCategoryAxisPlan(categoryLabels: ReadonlyArray<string>, layout: PlotLayout, spacing: 'bar' | 'line', axes: ReadonlyArray<PptxChartAxisFormatting> | undefined, selectedAxis?: PptxChartAxisFormatting, axisY?: number, categoryLevels?: ReadonlyArray<ReadonlyArray<string>>): CategoryAxisPlan;
/** Reorder category-bound data for non-interactive overlays and data tables. */
export declare function chartDataInCategoryOrder(chartData: PptxChartData, sourceIndices: ReadonlyArray<number>): PptxChartData;
//# sourceMappingURL=chart-category-axis.d.ts.map