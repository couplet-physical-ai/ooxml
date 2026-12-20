/**
 * Chart title text style: the font every binding draws `vm.title` with.
 *
 * Cascade (highest wins): the title's own `c:tx/c:rich` / `c:txPr` run
 * properties (`PptxChartStyle.titleFont*`), then the chart-style part's
 * title entry, then this viewer's fixed defaults (12 px, semi-bold, slate).
 * Returned as a framework-neutral descriptor the bindings map straight onto
 * SVG `<text>` attributes, so a chart authored with a 24 pt red title reads
 * the same in all five bindings.
 *
 * @module chart-title-style
 */
import type { PptxChartData } from 'ooxml-core/pptx';
/** Resolved SVG text attributes for the chart title. */
export interface ChartTitleTextStyle {
    /** `font-size`, in slide-px. */
    fontSize: number;
    /** `font-weight`. */
    fontWeight: number;
    /** `fill`. */
    fill: string;
    /** `font-family`, only when the title names a typeface. */
    fontFamily?: string;
}
/**
 * The lowest baseline that keeps a title of `fontSizePx` inside the chart:
 * its ascent (about 0.8em) plus the chart's own 8px top margin.
 */
export declare function titleBaselineFor(fontSizePx: number): number;
/**
 * Lower an automatic title baseline that a large title font would push out of
 * the chart (see {@link titleBaselineFor}), and move a top legend sitting in
 * the title band down by the same amount so the two do not collide.
 */
export declare function fitTitleBand(vm: {
    title: string | undefined;
    titleY: number;
    legendY: number;
    legend: readonly unknown[];
}, fontSizePx: number): {
    titleY: number;
    legendY: number;
};
/**
 * Resolve the title font for `chartData`. Pure; safe to call for a chart with
 * no title (the result is simply unused).
 */
export declare function resolveChartTitleTextStyle(chartData: PptxChartData | undefined): ChartTitleTextStyle;
//# sourceMappingURL=chart-title-style.d.ts.map