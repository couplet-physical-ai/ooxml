/**
 * chart-ex-insert-defaults.ts: sensible default `categories` / `series` /
 * `categoryLevels` shapes for the six Office 2016+ ChartEx types that were
 * creatable at the core level (`createChartElement`, `ChartBuilder`, the MCP
 * `createChart` / `updateChart` tools) but never reachable from any binding's
 * Insert Chart or Change Chart Type UI: histogram, funnel, treemap, sunburst,
 * boxWhisker, regionMap. Also builds the `'pareto'` insert-time shape: not a
 * seventh ChartEx type (there is no standalone `PptxChartType` for it, see
 * docs/guide/limitations.md's ChartEx row) but a distinct dropdown entry that
 * asks for the same histogram-plus-cumulative-percentage-line representation
 * the MCP `createChart`/`updateChart` tools build for their `chartType:
 * "pareto"` alias.
 *
 * `insert-chart.ts`'s one-size-fits-all default (three generic categories,
 * one ascending series) does not look like any of these once rendered:
 * a histogram needs raw observations rather than pre-binned categories, a
 * treemap/sunburst needs a two-level hierarchy, a box-and-whisker needs
 * several observations per category (each series contributes one sample per
 * category, per `computeBoxWhiskerGeometry` in `chart-box-whisker.ts`), a
 * region map needs category labels that actually resolve to a region code
 * (see `REGION_ALIAS_MAP` in `chart-region-map-alias.ts`) or it renders as an
 * empty map with every row in the "unmatched" fallback table, and a Pareto
 * chart needs a second series carrying the cumulative-percentage line.
 *
 * Kept separate from `insert-chart.ts` so that file stays a thin dispatcher;
 * this module owns only the per-type sample data.
 *
 * @module render/chart-ex-insert-defaults
 */
import type { ChartSeriesInput, PptxChartType } from 'ooxml-core/pptx';
/**
 * The chart-family tokens `buildChartExInsertData` can be asked to shape.
 * Widens {@link PptxChartType} with `'pareto'`, the Insert Chart / Change
 * Chart Type dropdown entry for docs/guide/limitations.md's histogram +
 * paretoLine representation: "Pareto" is not a distinct `PptxChartType` (see
 * that doc's ChartEx row), so it only ever exists as this insert-time shape
 * request, never as a value stored in `PptxChartData.chartType`.
 */
export type ChartExInsertKind = PptxChartType | 'pareto';
/** The insert-time default data shape for one chart type. */
export interface ChartExInsertData {
    categories: string[];
    series: ChartSeriesInput[];
    /** ChartEx hierarchy levels in leaf-to-root order (treemap / sunburst only). */
    categoryLevels?: string[][];
}
/**
 * Build the default `categories` / `series` (and, for hierarchical types,
 * `categoryLevels`) for a ChartEx type that needs a shape other than the
 * generic ascending three-category series. Returns `undefined` for every
 * other {@link PptxChartType}, so callers fall back to the generic default.
 */
export declare function buildChartExInsertData(chartType: ChartExInsertKind): ChartExInsertData | undefined;
//# sourceMappingURL=chart-ex-insert-defaults.d.ts.map