/**
 * The box, callout pointer and leader line PowerPoint draws around a chart
 * data label (`c:dLbls/c:spPr`, `c15:spPr/a:prstGeom`, `c15:showLeaderLines`;
 * parsed by core's `chart-data-label-box.ts`).
 *
 * COM-verified against charts-com.pptx slide 17: series 1's labels are pale
 * yellow `wedgeRectCallout` boxes whose pointer reaches the top of their bar,
 * including the one label the author dragged away. They used to render as
 * bare text. The decorations are ordinary polygon / line primitives placed
 * BEFORE the label text in paint order, so every binding draws them with no
 * projector change.
 *
 * @module chart-data-label-callout
 */
import type { PptxChartData, PptxChartSeries } from 'ooxml-core/pptx';
import type { SvgPrimitive, SvgText } from './chart-view-model-types.js';
/**
 * How far PowerPoint lifts an unmoved callout label off its point so the
 * pointer shows (COM: charts-com.pptx slide 17, about one and a half label
 * lines); 0 for a plain label or one the author dragged.
 */
export declare function calloutLabelLift(chartData: PptxChartData, series: PptxChartSeries, fontSize: number, moved: boolean): number;
/**
 * Decorations for one data label: its box (a callout pointing at `target`
 * when the label box is a `wedge*Callout`), or a leader line from a moved
 * label back to its point. Empty when the label authors none of these.
 *
 * @param moved Whether the label was dragged (`c:dLbl/c:layout`); PowerPoint
 *              draws a leader line only for a moved label, callout or not.
 */
export declare function buildDataLabelDecorations(chartData: PptxChartData, series: PptxChartSeries, label: SvgText, target: {
    x: number;
    y: number;
}, moved: boolean): SvgPrimitive[];
/**
 * {@link buildDataLabelDecorations} for the label of point `pointIndex`,
 * reading whether the author dragged it (`c:dLbl/c:layout`) itself. The
 * `target` is what PowerPoint points the callout and leader line at: the
 * marker (line, scatter, radar), the bubble or band centre (bubble, area), the
 * rim (pie) or the middle of the ring (doughnut).
 */
export declare function buildPointLabelDecorations(chartData: PptxChartData, series: PptxChartSeries, pointIndex: number, label: SvgText, target: {
    x: number;
    y: number;
}): SvgPrimitive[];
/**
 * Push a point's label and, into `boxes`, its decorations (see
 * {@link buildPointLabelDecorations}). A builder appends `boxes` after its own
 * marks, so the box sits over the series and under the label text.
 */
export declare function pushPointLabel(dataLabels: SvgText[], boxes: SvgPrimitive[], chartData: PptxChartData, series: PptxChartSeries, pointIndex: number, target: {
    x: number;
    y: number;
}, label: SvgText): void;
//# sourceMappingURL=chart-data-label-callout.d.ts.map