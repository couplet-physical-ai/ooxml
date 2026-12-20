/**
 * Data-label formats on the slide: the label box fill, transparency and
 * border (through the existing label decorations), and the labels' shadow
 * and glow, cast by each label box, or by the label text when the labels
 * have no box.
 *
 * @module render/chart-format/chart-format-render-labels
 */
import type { PptxChartData, PptxChartElementFill } from 'ooxml-core/pptx';
import type { ChartViewModel } from '../chart-view-model-types.js';
/** Fill kinds a box paints itself (gradients of the chart and plot area have model fields). */
export declare const paints: (fill: PptxChartElementFill | undefined, ownGradient: boolean) => boolean;
/**
 * Render-only copy of `data` whose data-label boxes follow the data-label
 * formats (colour, transparency, border), for the label decorations.
 */
export declare function withElementFormatLabelBoxes(data: PptxChartData): PptxChartData;
/**
 * Shadow and glow of the data labels: cast by each label's box when the
 * labels have a fill or border, by the label text otherwise (that case is
 * drawn with the Text Options pass, from the label format's effects).
 */
export declare function dataLabelEffectsMarkup(vm: ChartViewModel, data: PptxChartData): string;
/** Text-shaped shadow and glow of unboxed data labels, through the Text Options pass. */
export declare function withLabelTextEffects(data: PptxChartData): PptxChartData;
//# sourceMappingURL=chart-format-render-labels.d.ts.map