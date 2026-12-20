/**
 * chart-view-model-kinds.ts: the supported chart kinds, their preserveAspectRatio
 * and the chart-type to kind resolver. Split out of `chart-view-model.ts`,
 * which re-exports everything here.
 *
 * @module chart-view-model-kinds
 */
export type SupportedChartKind = 'bar' | 'line' | 'area' | 'pie' | 'doughnut' | 'scatter' | 'bubble' | 'radar' | 'combo' | 'stock' | 'surface' | 'treemap' | 'waterfall' | 'regionMap' | 'funnel' | 'sunburst' | 'histogram' | 'boxWhisker';
/**
 * The `preserveAspectRatio` a chart kind's `<svg>` must carry.
 *
 * Cartesian charts stretch to fill the element box (`none`); the kinds whose
 * geometry is round or laid out on a fixed-ratio canvas (pie, doughnut, radar,
 * and the region map's 1000x500 world outline) keep their proportions instead.
 *
 * A pure decision function because all five bindings need the same answer and
 * four of them had written their own copy of the `kind === 'pie' || ...` chain;
 * one of the copies (React's) disagreed with the rest.
 */
export declare function chartPreserveAspectRatio(kind: SupportedChartKind | 'unsupported'): 'none' | 'xMidYMid meet';
export declare function resolveChartKind(chartType: string): SupportedChartKind | 'unsupported';
//# sourceMappingURL=chart-view-model-kinds.d.ts.map