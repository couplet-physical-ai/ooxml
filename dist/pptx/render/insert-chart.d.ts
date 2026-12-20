import type { ChartPptxElement, PptxChartBarDirection, PptxChartType } from 'ooxml-core/pptx';
/**
 * Dropdown ids for the insert-chart menu. Distinct from `PptxChartType`
 * because PowerPoint offers Column (vertical) and Bar (horizontal) as two
 * entries over the same underlying `'bar'` chart type, and because `'pareto'`
 * has no `PptxChartType` of its own: it is a dropdown entry that resolves to
 * `type: 'histogram'` (see docs/guide/limitations.md's ChartEx row) with a
 * frequency-plus-cumulative-percentage default shape. The other six ChartEx
 * ids (`histogram` through `regionMap`) map one-to-one onto their chart type.
 */
export type InsertChartKind = 'column' | 'bar' | 'line' | 'pie' | 'doughnut' | 'area' | 'scatter' | 'histogram' | 'pareto' | 'funnel' | 'treemap' | 'sunburst' | 'boxWhisker' | 'regionMap';
/** Chart types surfaced in the insert toolbar dropdown, with translatable labels. */
export interface InsertChartTypeOption {
    /** Stable dropdown value; also what `createDefaultChartElement` accepts. */
    id: InsertChartKind;
    /** The underlying chart family written into `chartData.chartType`. */
    type: PptxChartType;
    /** Bar direction for the two bar-family entries (`c:barDir`). */
    barDirection?: PptxChartBarDirection;
    /** i18n key for the dropdown label. */
    labelKey: string;
    /** English fallback label (bindings should prefer {@link labelKey}). */
    label: string;
}
/**
 * The chart types offered when inserting a new chart: the common cartesian /
 * pie families plus the six Office 2016+ ChartEx kinds that core has always
 * been able to create (histogram, funnel, treemap, sunburst, boxWhisker,
 * regionMap) but that no binding previously exposed here, plus `'pareto'`, a
 * `histogram`-family entry with its own default data (see
 * `chart-ex-insert-defaults.ts`) so the "Pareto" gap docs/guide/limitations.md
 * described is a directly clickable entry rather than something that only the
 * SDK / MCP `chartType: "pareto"` alias could build. Every binding renders the
 * same dropdown from this list so the UX matches across frameworks. Column and
 * Bar mirror PowerPoint's split: both are the `'bar'` family, distinguished by
 * `c:barDir` (vertical columns vs horizontal bars).
 */
export declare const INSERT_CHART_TYPES: readonly InsertChartTypeOption[];
/** Default insert-chart dropdown entry used when none is supplied. */
export declare const DEFAULT_INSERT_CHART_KIND: InsertChartKind;
/**
 * Default chart type used when none is supplied.
 *
 * @deprecated Use {@link DEFAULT_INSERT_CHART_KIND}; kept for callers that
 * still pass a raw `PptxChartType`.
 */
export declare const DEFAULT_INSERT_CHART_TYPE: PptxChartType;
/** Grouping choices the Insert Chart dialog offers for the families that stack. */
export type InsertChartGrouping = 'clustered' | 'stacked' | 'percentStacked';
/** The Insert Chart dialog's grouping entries, with translatable labels. */
export declare const INSERT_CHART_GROUPINGS: ReadonlyArray<{
    id: InsertChartGrouping;
    labelKey: string;
    label: string;
}>;
/** The insert entries whose chart family offers a grouping. */
export declare const GROUPED_INSERT_CHART_KINDS: readonly InsertChartKind[];
/** What the Insert Chart dialog chose besides the chart type. */
export interface InsertChartOptions {
    /** Chart title; the default sample title when undefined, none when empty. */
    title?: string;
    /** Grouping of a {@link GROUPED_INSERT_CHART_KINDS} entry. */
    grouping?: InsertChartGrouping;
    /** Show the legend (default true). */
    hasLegend?: boolean;
    /** Host-supplied data in place of the sample categories and series. */
    data?: InsertChartData;
}
/** Categories and series a host inserts instead of the sample data. */
export interface InsertChartData {
    categories: readonly string[];
    series: ReadonlyArray<{
        name: string;
        values: readonly number[];
    }>;
}
/** Whether host chart data can be inserted: named series of finite numbers, one value per category. */
export declare function isValidInsertChartData(data: InsertChartData | undefined): boolean;
/** Optional position overrides when inserting a chart. */
export interface InsertChartPosition {
    x?: number;
    y?: number;
    width?: number;
    height?: number;
}
/**
 * Build a sensible default chart element for the given insert-dropdown entry.
 *
 * Produces three sample categories, one "Series 1" with sample values, the
 * legend enabled, and a default position/size. The result is a self-contained
 * {@link ChartPptxElement} (chartData only) ready to push onto a slide.
 *
 * @param chartKind - The dropdown entry (or a raw chart family) to create.
 *   `'column'` yields vertical columns, `'bar'` horizontal bars.
 * @param position - Optional position/size overrides.
 * @param options - The Insert Chart dialog's title, grouping and legend choices.
 * @returns A valid {@link ChartPptxElement} with a fresh id.
 */
export declare function createDefaultChartElement(chartKind?: InsertChartKind | PptxChartType, position?: InsertChartPosition, options?: InsertChartOptions): ChartPptxElement;
//# sourceMappingURL=insert-chart.d.ts.map