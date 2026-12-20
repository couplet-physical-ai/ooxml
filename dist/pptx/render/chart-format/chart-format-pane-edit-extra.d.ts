/**
 * Field changes of the newer chart Format pane sections (gradient details,
 * pattern and picture fills, 3-D Format and Text Options), turned into a
 * format patch for `withChartElementFormat`.
 *
 * @module render/chart-format/chart-format-pane-edit-extra
 */
import type { ChartElementFormatPatch, ChartElementFormatView, PptxChartElementText, PptxChartGradientFill } from 'ooxml-core/pptx';
import type { ChartFormatFieldValue } from './chart-format-pane-types.js';
export { DEFAULT_CHART_TEXTURE } from '../../../chart/format-pane-fill-kinds.js';
/** A light-to-colour gradient for a line or text switched to Gradient. */
export declare function defaultChartGradient(color: string | undefined): PptxChartGradientFill;
/** `gradient` with one detail field (`gradientType|Start|End|Angle`) changed, or `null`. */
export declare function editGradient(gradient: PptxChartGradientFill, detail: string, value: ChartFormatFieldValue): PptxChartGradientFill | null;
/** Picture and pattern details of the Fill section. */
export declare function fillDetailPatch(view: ChartElementFormatView, field: string, value: ChartFormatFieldValue): ChartElementFormatPatch | null;
/** One 3-D Format field (`threeD.*`). */
export declare function threeDPatch(view: ChartElementFormatView, field: string, value: ChartFormatFieldValue): ChartElementFormatPatch | null;
/** One Text Options field (`text.*`). */
export declare function textPatch(view: ChartElementFormatView, field: string, value: ChartFormatFieldValue, defaults: {
    shadow: NonNullable<PptxChartElementText['effects']>['shadow'];
    glow: NonNullable<PptxChartElementText['effects']>['glow'];
}): ChartElementFormatPatch | null;
//# sourceMappingURL=chart-format-pane-edit-extra.d.ts.map