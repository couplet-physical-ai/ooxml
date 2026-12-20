/**
 * chart-data-label-text.ts: what a chart data label actually SAYS.
 *
 * `c:dLbls` does not just switch labels on. It carries `c:showVal`,
 * `c:showCatName`, `c:showSerName`, `c:showPercent`, `c:showBubbleSize` and
 * `c:separator`, and PowerPoint combines whichever are set. Every builder in
 * this engine used to print `formatAxisValue(value, numberFormat)` regardless,
 * so a pie configured to show percentages - the most common labelled chart in a
 * business deck - displayed raw values, and a combined "Category, 34%" label was
 * impossible.
 *
 * The flags live in three places and override each other in this order:
 *
 *   1. the per-point `c:dLbl` for this index (highest),
 *   2. the SERIES-level `c:ser/c:dLbls`,
 *   3. the chart-type-level `c:*Chart/c:dLbls` (lowest).
 *
 * Order 2 is the one that matters in practice and the one that was missing:
 * PowerPoint writes the user's choices onto the series and leaves the
 * chart-type-level group all-zero, so reading only the chart level reports
 * "show nothing" for a chart that visibly shows percentages. Verified against a
 * COM-authored pie in `e2e/fixtures/chart-data-fidelity.pptx`.
 *
 * @module chart-data-label-text
 */
import type { PptxChartData, PptxChartLegendTextStyle, PptxChartSeries } from 'ooxml-core/pptx';
import type { SvgText } from './chart-view-model.js';
/** The label content flags, after the three-level cascade has been applied. */
export interface ResolvedDataLabelContent {
    showValue: boolean;
    showCategory: boolean;
    showSeriesName: boolean;
    showPercent: boolean;
    showBubbleSize: boolean;
    /** Text joining the enabled components. PowerPoint's default is `", "`, or a newline for category + percentage. */
    separator: string;
    /** `c:dLbl/c:delete`: this one label is suppressed. */
    deleted: boolean;
    /** Literal `c:dLbl/c:tx/c:rich` text, which replaces everything else. */
    customText?: string;
}
/**
 * Resolve the label content flags for one point.
 *
 * When NOTHING anywhere sets a content flag the result is "value only", which is
 * what every builder did unconditionally before this module existed, so charts
 * with no `c:dLbls` content markup render byte-identically.
 */
export declare function resolveDataLabelContent(chartData: PptxChartData, series: PptxChartSeries, pointIndex: number): ResolvedDataLabelContent;
/** Inputs `buildDataLabelText` needs beyond the chart and series. */
export interface DataLabelTextParams {
    chartData: PptxChartData;
    series: PptxChartSeries;
    pointIndex: number;
    value: number;
    /**
     * Denominator for `c:showPercent`. Defaults to the sum of this series'
     * absolute values, which is what a percentage means on a pie / doughnut /
     * ofPie, the only kinds PowerPoint offers the flag for.
     */
    percentBase?: number;
}
/** A built data label: its text, and the `[Red]`/`[Blue]` colour it carries, if any. */
export interface DataLabelTextResult {
    text: string;
    /**
     * A colour from the resolved number-format's `[Red]`/`[Blue]`/etc. section
     * (see the number-format module of ooxml-core/chart). Only set when the label renders AS the
     * formatted value with no other combined component: a joined "Category,
     * -42" label has no way to tint just the number in one flat `<text>`
     * element, so the caller's own default colour applies there instead.
     */
    color?: string;
}
/**
 * Build the text of one data label, or `undefined` when the label is deleted or
 * resolves to nothing. Pure: the caller decides where to draw it.
 */
export declare function buildDataLabelText(params: DataLabelTextParams): DataLabelTextResult | undefined;
/**
 * Resolve one label's own font (`c:dLbl`/`c:dLbls`/`c:ser`-`c:dLbls`/
 * ChartEx `cx:dataLabel`/`cx:dataLabels` `txPr`, C2-G1 data-label half),
 * following the same point > series > chart-type cascade the content flags
 * and number format already use. Returns `undefined` when nothing at any
 * level authored a font, so an untouched chart keeps whatever fixed default
 * the caller already draws with.
 */
export declare function resolveDataLabelTextStyle(chartData: PptxChartData, series: PptxChartSeries, pointIndex: number): PptxChartLegendTextStyle | undefined;
/**
 * Convert a resolved data-label font ({@link resolveDataLabelTextStyle}) into
 * the `SvgText` fields it overrides, in the units `SvgText` expects (px, not
 * points; `bold`/`italic` as the CSS-shaped `fontWeight`/`fontStyle`).
 *
 * Every field is independent and omitted when the source `txPr` (classic
 * `c:dLbls`/`c:dLbl`, or ChartEx `cx:dataLabels`/`cx:dataLabel`, which core
 * parses onto this SAME `txPr` field, see this module's header) didn't set
 * it, so a caller spreads the result over its own fixed label defaults
 * without clobbering fields the source left alone. Returns `{}` (a no-op
 * spread) for `undefined`, so every call site can use this unconditionally.
 */
export declare function dataLabelFontOverride(style: PptxChartLegendTextStyle | undefined): Partial<Pick<SvgText, 'fontFamily' | 'fontSize' | 'fontWeight' | 'fontStyle' | 'fill'>>;
//# sourceMappingURL=chart-data-label-text.d.ts.map