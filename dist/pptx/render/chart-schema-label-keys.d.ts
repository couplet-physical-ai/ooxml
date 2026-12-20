/**
 * chart-schema-label-keys.ts: i18n keys for the chart wire tokens a binding may
 * have to spell out even when it is not driving the select from
 * `chart-editor-options`.
 *
 * WHY separate from `chart-editor-options.ts`: that module owns OPTION LISTS
 * (which values a control offers). These are LOOKUPS (how one value is
 * spelled), which is what a binding needs when the value set is fixed
 * elsewhere: an axis whose `axisType` is used as a fallback caption, or a panel
 * that offers chart types the shared option list does not carry. Keeping them
 * apart means adding a translation never changes anybody's option set.
 *
 * @module render/chart-schema-label-keys
 */
import type { PptxChartType } from 'ooxml-core/pptx';
/**
 * Every `PptxChartType`, including the ones `CHART_TYPE_OPTIONS` leaves out,
 * plus `'pareto'`: `CHART_TYPE_OPTIONS`'s own dropdown entry for it (see
 * docs/guide/limitations.md's ChartEx row), which has no `PptxChartType` of
 * its own. The vanilla and Svelte panels offer funnel/treemap/sunburst, which
 * React's type select does not, and were printing those three as raw tokens.
 */
export declare const CHART_TYPE_LABEL_KEYS: Readonly<Record<PptxChartType | 'pareto', string>>;
/** `c:barDir`-independent grouping modes (`c:grouping`). */
export declare const CHART_GROUPING_LABEL_KEYS: Readonly<Record<string, string>>;
/**
 * Axis element names. Panels fall back to the raw `axisType` when an axis has
 * no title, which is how `valAx` and `catAx` reached the user as caption text.
 */
export declare const CHART_AXIS_TYPE_LABEL_KEYS: Readonly<Record<string, string>>;
/**
 * Every `c:dLblPos` value. `DATA_LABEL_POSITION_OPTIONS` stops at the six a bar
 * or pie chart accepts; line and scatter charts additionally take above/below/
 * left/right, which two panels offered as bare `t`, `b`, `l`, `r`.
 */
export declare const CHART_DATA_LABEL_POSITION_LABEL_KEYS: Readonly<Record<string, string>>;
/** `c:trendline/c:trendlineType` values. */
export declare const CHART_TRENDLINE_LABEL_KEYS: Readonly<Record<string, string>>;
/** `c:errBars/c:errValType` values. */
export declare const CHART_ERROR_BAR_VALTYPE_LABEL_KEYS: Readonly<Record<string, string>>;
/** `c:marker/c:symbol` values. */
export declare const CHART_MARKER_SYMBOL_LABEL_KEYS: Readonly<Record<string, string>>;
/** `a:prstDash` values used by chart gridlines. */
export declare const CHART_GRIDLINE_DASH_LABEL_KEYS: Readonly<Record<string, string>>;
/** `c:errBars/c:errDir` values. */
export declare const CHART_ERROR_BAR_DIRECTION_LABEL_KEYS: Readonly<Record<string, string>>;
/**
 * Caption for the fallback tile a binding paints when a chart element carries
 * no renderable series (an unsupported type, or data that failed to enrich).
 *
 * Vue, Svelte and Vanilla each built this string by hand as
 * `` `Chart: ${chartType}` ``, which put an untranslated English word and a raw
 * OOXML token on the slide. React and Angular paint no such tile at all, so
 * this is the only place the wording exists; keeping it here is what stops the
 * three that do from drifting again.
 *
 * @param chartType - Wire token from `PptxChartData.chartType`.
 * @param translate - The binding's translator. It must support the `{{type}}`
 *   interpolation used by `pptx.chart.placeholderLabel`.
 */
export declare function chartPlaceholderLabel(chartType: PptxChartType | string | undefined, translate: (key: string, params?: Record<string, string>) => string): string;
//# sourceMappingURL=chart-schema-label-keys.d.ts.map