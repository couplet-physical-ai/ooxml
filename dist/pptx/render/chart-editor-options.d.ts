/**
 * Chart-inspector option catalogues: the pure, framework-agnostic value lists
 * (and supported-type Sets) that drive the advanced chart editor's selects and
 * conditional sections. Lifted out of the per-binding inspector code so React,
 * Vue, and Angular consume one source of truth instead of duplicating the
 * (long) option arrays.
 *
 * Each option carries both a plain-ASCII `label` (for non-i18n consumers) and
 * a `labelKey` (a `pptx.chart.*` dotted key resolvable via each binding's
 * translation function, defined in `pptx-viewer-shared/i18n`). The `labelKey`
 * values mirror React's local `chart-panel-constants.ts`, which keeps its own
 * copy of these tables for historical reasons but resolves to the same keys.
 */
import type { PptxChartData, PptxChartDataLabelPosition, PptxChartType } from 'ooxml-core/pptx';
/** Display units selectable for a value axis (empty string = none). */
export type ChartDisplayUnitsValue = '' | 'hundreds' | 'thousands' | 'tenThousands' | 'hundredThousands' | 'millions' | 'tenMillions' | 'hundredMillions' | 'billions' | 'trillions';
/** Tick-label positions for an axis. */
export type ChartTickLabelPosition = 'nextTo' | 'high' | 'low' | 'none';
/** Data-label content flags (chart-level `c:show*`). */
export type ChartDataLabelContentKey = 'showValue' | 'showCategory' | 'showSeriesName' | 'showPercent' | 'showLegendKey';
/**
 * Data-label position values (empty string = type default). The non-empty
 * members are exactly the nine `c:dLblPos` schema values core models as
 * {@link PptxChartDataLabelPosition}; the select used to offer five of them,
 * so a line/scatter chart's "Above" / "Left" labels could not be authored.
 */
export type ChartDataLabelPositionValue = '' | PptxChartDataLabelPosition;
/** Trendline regression types (empty string = none). */
export type ChartTrendlineValue = '' | 'linear' | 'exponential' | 'logarithmic' | 'polynomial' | 'power' | 'movingAvg';
/** Error-bar value calculation types (empty string = none). */
export type ChartErrorBarValType = '' | 'fixedVal' | 'percentage' | 'stdDev' | 'stdErr';
/** Error-bar display directions. */
export type ChartErrorBarType = 'both' | 'plus' | 'minus';
/** Marker symbols (empty string = auto, omits the marker). */
export type ChartMarkerSymbolValue = '' | 'none' | 'circle' | 'square' | 'diamond' | 'triangle' | 'x' | 'star' | 'plus' | 'dot' | 'dash';
/** Gridline dash styles (empty string = default). */
export type ChartGridlineDashValue = '' | 'solid' | 'dash' | 'dot' | 'dashDot' | 'lgDash' | 'sysDash' | 'sysDot';
/** A simple value/label option for a `<select>`. */
export interface ChartOption<V> {
    value: V;
    label: string;
    labelKey: string;
}
/**
 * The value a "Change Chart Type" select may carry. Widens {@link PptxChartType}
 * with `'pareto'`, a `histogram`-family entry that has no `PptxChartType` of
 * its own (see docs/guide/limitations.md's ChartEx row): selecting it converts
 * to `chartType: 'histogram'` and appends the cumulative-percentage series
 * `applyParetoConversion` builds, rather than being stored verbatim on
 * `PptxChartData.chartType`.
 */
export type ChartTypeSelectValue = PptxChartType | 'pareto';
export declare const CHART_TYPE_OPTIONS: ReadonlyArray<ChartOption<ChartTypeSelectValue>>;
export declare const GROUPING_OPTIONS: ReadonlyArray<ChartOption<PptxChartData['grouping']>>;
export declare const LEGEND_POSITION_OPTIONS: ReadonlyArray<ChartOption<string>>;
export declare const TICK_LABEL_POSITION_OPTIONS: ReadonlyArray<ChartOption<ChartTickLabelPosition>>;
export declare const DISPLAY_UNITS_OPTIONS: ReadonlyArray<ChartOption<ChartDisplayUnitsValue>>;
export declare const DATA_LABEL_CONTENT_OPTIONS: ReadonlyArray<{
    key: ChartDataLabelContentKey;
    label: string;
    labelKey: string;
}>;
export declare const DATA_LABEL_POSITION_OPTIONS: ReadonlyArray<ChartOption<ChartDataLabelPositionValue>>;
export declare const TRENDLINE_TYPE_OPTIONS: ReadonlyArray<ChartOption<ChartTrendlineValue>>;
export declare const ERROR_BAR_VALTYPE_OPTIONS: ReadonlyArray<ChartOption<ChartErrorBarValType>>;
export declare const ERROR_BAR_TYPE_OPTIONS: ReadonlyArray<ChartOption<ChartErrorBarType>>;
export declare const MARKER_SYMBOL_OPTIONS: ReadonlyArray<ChartOption<ChartMarkerSymbolValue>>;
export declare const GRIDLINE_DASH_OPTIONS: ReadonlyArray<ChartOption<ChartGridlineDashValue>>;
export declare const COMBO_SERIES_TYPE_OPTIONS: ReadonlyArray<ChartOption<'' | PptxChartType>>;
export * from './chart-editor-support.js';
/**
 * Apply an inspector patch to a chart's data, routing a `chartType` change
 * through core's {@link chartDataChangeType} (which clears grouping the new
 * type doesn't support and adapts the category/series shape) instead of a
 * plain shallow merge. A `chartType` of `'pareto'` (see
 * {@link ChartTypeSelectValue}) is routed through {@link applyParetoConversion}
 * instead, since it has no `chartDataChangeType` target of its own. Every
 * other field is a plain merge.
 *
 * Every binding's chart type/title/grouping selector needs exactly this
 * "is this patch a type change?" branch; it was independently re-implemented
 * in React and Vue with identical logic before being centralized here.
 */
export declare function patchChartData(data: PptxChartData, patch: Omit<Partial<PptxChartData>, 'chartType'> & {
    chartType?: ChartTypeSelectValue;
}): PptxChartData;
//# sourceMappingURL=chart-editor-options.d.ts.map