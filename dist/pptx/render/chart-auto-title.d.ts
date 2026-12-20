/**
 * The text a chart's title shows, including PowerPoint's AUTO title.
 *
 * The rule (single series name, "Chart Title" otherwise, chartex families never take the series
 * name) lives in `ooxml-core/chart` (`auto-title`); this module applies it to `PptxChartData`.
 * Every chart family's view model resolves its title through here, so the 2D chart and the 3D
 * chart's chrome overlay agree.
 *
 * @module chart-auto-title
 */
import { CHART_AUTO_TITLE } from 'ooxml-core/chart';
import type { PptxChartData } from 'ooxml-core/pptx';
export { CHART_AUTO_TITLE };
/**
 * A classic chart with NO `c:title` element still gets an auto title when it plots exactly one
 * series and `c:autoTitleDeleted` is not set (COM-verified, charts-com.pptx slides 5, 6 and 24).
 * Returns the chart with `style.hasTitle` switched on in that case, so the layout reserves the
 * title band; otherwise the chart itself.
 */
export declare function withAutoTitle(chartData: PptxChartData): PptxChartData;
/** The title text to draw, or `undefined` when the chart shows no title. */
export declare function resolveChartTitleText(chartData: PptxChartData): string | undefined;
//# sourceMappingURL=chart-auto-title.d.ts.map