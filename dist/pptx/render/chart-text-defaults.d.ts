/**
 * chart-text-defaults.ts: resolves chart text styles field by field, starting
 * from the chart-wide style (`c:chartSpace/c:txPr` over the theme's minor
 * fonts, `PptxChartStyle.textStyle`).
 *
 * PowerPoint draws any chart text whose own `txPr` leaves a field unset with
 * the value from the next level up, ending at the chart-wide style. Core keeps
 * each level as authored, so a save never copies one level into another; the
 * cascade is applied here, on what the view-model is built from.
 *
 * @module chart-text-defaults
 */
import type { PptxChartData, PptxChartLegendTextStyle } from 'ooxml-core/pptx';
/**
 * Merge `levels` (outermost first) over the chart-wide text style, field by
 * field. Returns `undefined` when no level sets anything.
 */
export declare function resolveChartTextStyle(chartData: PptxChartData | undefined, ...levels: ReadonlyArray<PptxChartLegendTextStyle | undefined>): PptxChartLegendTextStyle | undefined;
/** `chartData` with each axis's text resolved through the chart-wide style. */
export declare function withChartTextDefaults(chartData: PptxChartData): PptxChartData;
//# sourceMappingURL=chart-text-defaults.d.ts.map