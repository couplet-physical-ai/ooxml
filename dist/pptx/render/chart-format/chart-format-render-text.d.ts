/**
 * Draws Text Options (`c:txPr` fill, outline, shadow and glow, custom angle
 * and direction) on the chart texts: the title, legend entries, axis labels
 * and data labels, each falling back to the chart area's text options.
 *
 * A solid text colour already reaches the view model through the flat text
 * fields (the Format operation mirrors it); this pass adds what those cannot
 * carry: transparency, no fill, gradient fill, outline, shadow and glow, as
 * text drawn into an effect image under the real text nodes (which are kept,
 * transparent where the image draws their body, for selection and
 * hit-testing), and a custom angle or direction on axis labels.
 *
 * Text in the effect image uses the browser's installed fonts: a web font
 * the page loaded is not visible inside an SVG image, so a chart whose text
 * uses one draws its gradient, outline, shadow or glow in a fallback face.
 *
 * @module render/chart-format/chart-format-render-text
 */
import type { PptxChartData, PptxChartElementText } from 'ooxml-core/pptx';
import type { ChartViewModel } from '../chart-view-model-types.js';
/** The text options of `key` over the chart area's (chart-wide) ones. */
export declare function effectiveTextFormat(data: PptxChartData, key: string): PptxChartElementText | undefined;
/** Apply the Text Options of `data` to `vm`; returns the effect-image markup for the texts. */
export declare function applyTextFormats(vm: ChartViewModel, data: PptxChartData): {
    vm: ChartViewModel;
    markup: string;
};
//# sourceMappingURL=chart-format-render-text.d.ts.map