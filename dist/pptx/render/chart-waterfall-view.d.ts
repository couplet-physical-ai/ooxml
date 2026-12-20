/**
 * View-model builder for the waterfall chart kind.
 *
 * Split out of `chart-waterfall-map.ts` (which re-exports this) to keep that
 * file's two unrelated chart kinds (waterfall, regionMap) each under the
 * repo's per-file line budget.
 *
 * Ported from:
 *   packages/react/src/viewer/utils/chart-waterfall-combo.tsx  (waterfall only)
 *
 * Waterfall - running-total bars with positive/negative/total colouring and
 *             dashed connector lines between bars.
 *
 * @module chart-waterfall-view
 */
import type { PptxChartData, PptxElement } from 'ooxml-core/pptx';
import type { ChartViewModel } from './chart-view-model.js';
/** The Increase / Decrease / Total colours for a waterfall's palette. */
export declare function waterfallRoleColors(colorPalette: readonly string[] | undefined): {
    increase: string;
    decrease: string;
    total: string;
};
/**
 * Build the view-model for a waterfall chart.
 *
 * Each bar starts from the running total of all previous values; the last bar
 * shows the grand total (reset to 0 base).  Positive values get a green fill,
 * negative values get a red fill, and the final total bar uses indigo.
 * Dashed connector lines join adjacent bar tops/bottoms.
 *
 * Mirrors `renderWaterfallChart` in React's `chart-waterfall-combo.tsx`.
 */
export declare function buildWaterfallViewModel(element: PptxElement, chartData: PptxChartData, categoryLabels: ReadonlyArray<string>): ChartViewModel;
//# sourceMappingURL=chart-waterfall-view.d.ts.map