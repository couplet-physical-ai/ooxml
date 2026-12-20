/**
 * View-model builder for the sunburst chart kind: concentric arc rings, one
 * ring per series (or, for a ChartEx hierarchy, one ring per category
 * level), each ring split into arc segments proportional to abs(value).
 *
 * Split out of `chart-funnel-sunburst.ts` (which re-exports this) to keep
 * that file's funnel + sunburst builders each under the repo's per-file
 * line budget.
 *
 * Ported from:
 *   packages/react/src/viewer/utils/chart-sunburst-funnel.tsx (renderSunburstChart)
 *   packages/vue/src/viewer/components/chart/SunburstChart.vue
 *
 * @module chart-sunburst-view
 */
import type { PptxChartData, PptxElement } from 'ooxml-core/pptx';
import type { ChartViewModel } from './chart-view-model.js';
/**
 * Build the view-model for a sunburst chart: concentric arc rings, one per
 * series. Mirrors `renderSunburstChart` (React) / `SunburstChart.vue`.
 */
export declare function buildSunburstViewModel(element: PptxElement, chartData: PptxChartData, categoryLabels: ReadonlyArray<string>): ChartViewModel;
//# sourceMappingURL=chart-sunburst-view.d.ts.map