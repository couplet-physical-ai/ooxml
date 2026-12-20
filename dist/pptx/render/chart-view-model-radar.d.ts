/**
 * chart-view-model-radar.ts: the radar / spider view-model builder. Split out
 * of `chart-view-model.ts`.
 *
 * @module chart-view-model-radar
 */
import type { PptxChartData, PptxElement } from 'ooxml-core/pptx';
import type { ChartViewModel } from './chart-view-model-types.js';
/**
 * Build the view-model for a radar / spider chart. Polar, so it has no
 * cartesian gridlines/axes; ring + spoke geometry and the data polygons all
 * live in `primitives`, perimeter category labels in `categoryLabels`.
 * Mirrors React's `renderRadarChart` (chart-radar.tsx).
 */
export declare function buildRadarViewModel(element: PptxElement, chartData: PptxChartData, categoryLabels: ReadonlyArray<string>): ChartViewModel;
//# sourceMappingURL=chart-view-model-radar.d.ts.map