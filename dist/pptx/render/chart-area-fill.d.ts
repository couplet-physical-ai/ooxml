/**
 * The chart-area (and plot-area) background, resolved once for every binding.
 *
 * All five viewers painted a hardcoded `#0f172a11` wash across the whole chart
 * SVG. PowerPoint decks routinely write `<c:spPr><a:noFill/></c:spPr>` on
 * `c:chartSpace` and `c:plotArea` precisely so the chart floats on the slide;
 * the wash boxed every such chart into a visible grey panel that is not in the
 * source. Honouring the authored fill (an explicit `<a:noFill/>`) was the
 * first fix, but a chart with NO `c:spPr` at all (the common case: only a
 * deliberately-styled chart writes one) still fell back to the same synthetic
 * wash, which is just as wrong: real PowerPoint never paints a highlight box
 * behind an unstyled chart, it is fully transparent like the `noFill` case.
 * Measured against a real-world deck (a plain single-series bar chart with no
 * `c:chartSpace/c:spPr` at all) PowerPoint's own export shows no grey
 * anywhere; this module now treats "no fill recorded" the same whether the
 * source said `noFill` explicitly or said nothing, matching `plotAreaFill`
 * below, which never had a synthetic default in the first place.
 */
import type { PptxChartData } from 'ooxml-core/pptx';
/**
 * The wash the bindings used to paint whenever a chart declared no fill of
 * its own. No longer used as an automatic default for real chart data (see
 * the module doc comment); kept only for `buildFallbackViewModel`'s
 * unsupported/empty-chart placeholder, which has no chart data to read a fill
 * from and still wants a visible box to represent "a chart goes here".
 */
export declare const DEFAULT_CHART_AREA_FILL = "#0f172a11";
/**
 * SVG `fill` for the chart-area rect, or `undefined` when nothing should be
 * painted: the source declared `a:noFill`, or (matching real PowerPoint)
 * simply never wrote a `c:chartSpace/c:spPr` at all.
 */
export declare function chartAreaFill(chartData: PptxChartData | undefined): string | undefined;
/**
 * SVG `fill` for the plot-area rect, or `undefined` when nothing should be
 * painted. Unlike the chart area there is no default wash: a plot area that
 * says nothing inherits the chart area behind it.
 */
export declare function plotAreaFill(chartData: PptxChartData | undefined): string | undefined;
/**
 * SVG `rx`/`ry` corner radius for the chart-area rect when
 * `c:chartSpace/c:roundedCorners` is set, or `undefined` (square corners)
 * otherwise.
 */
export declare function chartAreaCornerRadius(chartData: PptxChartData | undefined): number | undefined;
//# sourceMappingURL=chart-area-fill.d.ts.map