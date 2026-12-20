/**
 * chart-view-model-layout.ts: plot-area layout math for the chart engine
 * (the plot inset, legend/title/data-table/secondary-axis reservations, and
 * `c:plotArea/c:layout/c:manualLayout` overrides). Chart chrome (gridlines,
 * axis / category labels) lives in `chart-view-model-chrome.ts`; legend
 * building lives in `chart-legend-build.ts`. All three are re-exported by
 * `chart-view-model.ts`.
 *
 * @module chart-view-model-layout
 */
import type { PptxChartData } from 'ooxml-core/pptx';
import type { PlotLayout, PlotLayoutOptions } from './chart-view-model-types.js';
export declare function computePlotLayout(elementWidth: number, elementHeight: number, chartData: PptxChartData, hasAxes: boolean, options?: PlotLayoutOptions): PlotLayout;
//# sourceMappingURL=chart-view-model-layout.d.ts.map