/**
 * chart-pie-labels.ts: pie / doughnut data-label placement, including outside
 * (`c:dLblPos` = `outEnd` / `bestFit`) labels with `c:leaderLines` connectors,
 * per-point manual drag offsets (`c:dLbl/c:layout`, C2-G15/limitations "Pie/
 * doughnut manual-layout label offset"), and a per-point font override
 * (`c:dLbl`/`c:dLbls` `txPr`, C2-G1 data-label half).
 *
 * PowerPoint pins pie data labels either INSIDE each slice (`ctr`, `inEnd`) or
 * OUTSIDE the rim (`outEnd`, `bestFit`). Outside labels are joined to their slice
 * by a leader line when `c:dLbls/c:showLeaderLines` is set (the default for
 * offset labels). The flat engine previously only produced centred inside labels;
 * this module adds the outside placement + leader-line geometry so offset pie
 * labels render with their connectors.
 *
 * @module chart-pie-labels
 */
import type { PptxChartDataLabelPosition, PptxChartManualLayout, PptxChartShapeProps } from 'ooxml-core/pptx';
import type { ChartAnchorPoint, ChartFrameSize } from './chart-manual-layout.js';
import type { PieSliceGeometry, SvgLine, SvgPrimitive, SvgText } from './chart-view-model.js';
/** One resolved label: its text plus any per-point styling overrides. */
export interface PieLabelContent {
    text: string;
    color?: string;
    /** Per-point font override (C2-G1 data-label half: `c:dLbl`/`c:dLbls` `txPr`), in points. */
    fontFamily?: string;
    fontSize?: number;
    bold?: boolean;
}
export interface PieLabelParams {
    slices: ReadonlyArray<PieSliceGeometry>;
    values: ReadonlyArray<number>;
    cx: number;
    cy: number;
    outerR: number;
    /** Resolved `c:dLblPos`; `outEnd` places labels outside the rim, `bestFit` inside or out. */
    position?: PptxChartDataLabelPosition;
    /** A point's own `c:dLblPos` (point > series > chart cascade), overriding `position`. */
    positionFor?: (pointIndex: number) => PptxChartDataLabelPosition | undefined;
    /** A doughnut has no `bestFit` of its own: its labels keep the ring placement. */
    doughnut?: boolean;
    /** `c:showLeaderLines`. Defaults to on for outside labels. */
    showLeaderLines?: boolean;
    /**
     * Leader-line stroke styling (`PptxChartDataLabelOptions.leaderLineStyle`,
     * resolved from the base `c:leaderLines/c:spPr` or its chart15-extension
     * mirror, `c:extLst/c:ext/c15:leaderLines/c:spPr`). Only the stroke colour
     * is honoured here; omit to keep this module's own default leader-line
     * colour (`#94a3b8`), which is what every chart rendered before this
     * extension was modelled.
     */
    leaderLineStyle?: PptxChartShapeProps;
    /** Series `c:numFmt` / cache format code applied to each label value. */
    numberFormat?: string;
    /**
     * Resolves the TEXT (and, for a value-only label, its `[Red]`/`[Blue]`
     * number-format colour, plus any per-point font override) of the label at
     * `pointIndex`, so `c:showPercent` / `c:showCatName` / `c:separator` can be
     * honoured (see `chart-data-label-text`). Returning `undefined` suppresses
     * that one label (a `c:dLbl/c:delete`). Omit to print the formatted value,
     * which is what this module did before the content flags were wired up.
     */
    labelText?: (pointIndex: number, value: number) => PieLabelContent | undefined;
    /**
     * Resolves this point's manual drag offset (`c:dLbl/c:layout/c:manualLayout`).
     * `frame` (the chart element's own pixel box, distinct from the pie's
     * `size x size` SVG viewBox) must be given alongside this for the offset to
     * apply; omit both to keep the automatic placement, matching every chart
     * this module rendered before manual layout support existed.
     */
    layoutFor?: (pointIndex: number) => PptxChartManualLayout | null | undefined;
    frame?: ChartFrameSize;
    /** The pie's own SVG viewBox size, needed to convert `frame`-space offsets. */
    svgWidth?: number;
    svgHeight?: number;
    /**
     * The label box / callout decorations for one label (see
     * `chart-data-label-callout`), given the point its pointer aims at: the
     * rim at the slice's mid-angle, or `targetRadius` out along it.
     */
    decorate?: (pointIndex: number, label: SvgText, target: ChartAnchorPoint) => SvgPrimitive[];
    /** Where along the mid-angle a callout points; defaults to `outerR` (the rim). */
    targetRadius?: number;
}
export interface PieLabelResult {
    labels: SvgText[];
    leaderLines: SvgLine[];
    /** Label boxes / callouts from `decorate`, painted under the labels. */
    boxes: SvgPrimitive[];
}
/** Whether a data-label position renders outside the pie rim (a doughnut's `bestFit` too). */
export declare function isOutsidePosition(position: PptxChartDataLabelPosition | undefined): boolean;
/**
 * Build pie/doughnut data labels. Inside positions reuse each slice's centroid
 * (white bold, centred). Outside positions place the label beyond the rim with a
 * leader line from the rim point to the label anchor. `bestFit` goes inside the
 * slice near the rim when the label fits, else just outside (`chart-pie-best-fit`).
 */
export declare function buildPieDataLabels(params: PieLabelParams): PieLabelResult;
//# sourceMappingURL=chart-pie-labels.d.ts.map