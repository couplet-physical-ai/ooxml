/**
 * Draws the chart element formats (`PptxChartData.elementFormats`, edited in
 * the Format panes or read from each element's `c:spPr`) that the flat chart
 * fields cannot express: fill and line transparency, outer shadow, glow,
 * soft edges, and the plot area / legend / title / axis label boxes.
 *
 * Everything lands in parts of the view model every binding already
 * projects: primitive opacity, a data-label box colour, and `<pattern>` defs
 * whose image is a self-contained SVG (`chart-format-effects-svg.ts`).
 * The boxes are composed into the chart-area background, so they paint
 * under the gridlines, labels and marks; series effects are a pattern-filled
 * rectangle placed just before that series' marks.
 *
 * @module render/chart-format/chart-format-render
 */
import type { PptxChartData } from 'ooxml-core/pptx';
import type { ChartViewModel } from '../chart-view-model-types.js';
import { withElementFormatLabelBoxes } from './chart-format-render-labels.js';
export { withElementFormatLabelBoxes };
/**
 * Apply the element formats of `data` to a finished view model, and strip
 * the build-time axis-line tags. A chart without formats beyond what the
 * flat fields draw comes back unchanged.
 */
export declare function applyChartElementFormats(vm: ChartViewModel, data: PptxChartData, elementId: string): ChartViewModel;
//# sourceMappingURL=chart-format-render.d.ts.map