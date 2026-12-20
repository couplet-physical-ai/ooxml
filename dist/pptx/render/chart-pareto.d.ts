import type { PptxChartSeries } from 'ooxml-core/pptx';
import { buildSecondaryAxis } from './chart-axis-render.js';
import type { ParetoEntry } from './chart-pareto-data.js';
import type { PlotLayout, SvgPrimitive, SvgText } from './chart-view-model.js';
export * from './chart-pareto-data.js';
/** Build cumulative percentage line marks in Pareto display order. */
export declare function buildParetoPrimitives(entries: ReadonlyArray<ParetoEntry>, layout: PlotLayout, series: PptxChartSeries, seriesIndex: number): SvgPrimitive[];
/** Build the fixed Pareto percentage axis using shared secondary-axis conventions. */
export declare function buildParetoAxis(layout: PlotLayout): {
    secondaryGridlines: ReturnType<typeof buildSecondaryAxis>['gridlines'];
    secondaryAxisLabels: SvgText[];
};
//# sourceMappingURL=chart-pareto.d.ts.map