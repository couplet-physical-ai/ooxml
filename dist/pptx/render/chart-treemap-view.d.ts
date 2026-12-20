/**
 * View-model builder for the treemap chart kind.
 *
 * Split out of `chart-surface-treemap.ts` (which re-exports this) to keep
 * that file's several chart-kind builders each under the repo's per-file
 * line budget.
 *
 * Ported from:
 *   packages/react/src/viewer/utils/chart-surface-treemap.tsx  (renderTreemapChart)
 *
 * @module chart-treemap-view
 */
import type { PptxChartData, PptxElement } from 'ooxml-core/pptx';
import type { ChartViewModel } from './chart-view-model.js';
/**
 * Build the view-model for a treemap chart.
 *
 * Uses a slice-and-dice layout (alternate horizontal/vertical splits) with
 * items sorted largest-first.  Inline labels are added when the cell is wide
 * enough.  Mirrors `renderTreemapChart` in React's `chart-surface-treemap.tsx`.
 */
export declare function buildTreemapViewModel(element: PptxElement, chartData: PptxChartData, categoryLabels: ReadonlyArray<string>): ChartViewModel;
//# sourceMappingURL=chart-treemap-view.d.ts.map