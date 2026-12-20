/**
 * View-model builder for the regionMap (choropleth) chart kind.
 *
 * Split out of `chart-waterfall-map.ts` (which re-exports this) to keep that
 * file's two unrelated chart kinds (waterfall, regionMap) each under the
 * repo's per-file line budget.
 *
 * Ported from:
 *   packages/react/src/viewer/utils/chart-map.tsx
 *
 * RegionMap - choropleth SVG with simplified world region outlines coloured by
 *             the first data series; unmatched regions fall back to a table.
 *
 * @module chart-region-map-view
 */
import type { PptxChartData, PptxElement } from 'ooxml-core/pptx';
import type { ChartViewModel } from './chart-view-model.js';
/**
 * Build the view-model for a regionMap (choropleth) chart.
 *
 * Matches category labels against known world regions, colours them by the
 * first series' values using a sequential blue colour scale, and renders a
 * simple colour-legend bar below the map.  Unmatched regions are collected
 * into a small fallback table rendered as SVG text rows.
 *
 * Mirrors `renderMapChart` in React's `chart-map.tsx`.
 */
export declare function buildRegionMapViewModel(element: PptxElement, chartData: PptxChartData, categoryLabels: ReadonlyArray<string>): ChartViewModel;
//# sourceMappingURL=chart-region-map-view.d.ts.map