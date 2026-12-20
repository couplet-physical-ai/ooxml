/**
 * chart-data-label-anchor.ts: `c:dLblPos` -> pixel anchor for bar / column /
 * line / area / scatter data labels, plus the per-point manual-drag offset
 * (`c:dLbl/c:layout`) applied on top of it.
 *
 * `c:dLblPos` is parsed and preserved end-to-end (`chart-data-label-parser.ts`,
 * `chart-data-labels-serializer.ts`) but every cartesian builder used a fixed
 * "outside end" offset regardless of its value: `ctr` (centred in a bar),
 * `inBase` / `inEnd` (inside the bar, near the base / value end) and the
 * line/scatter `t`/`b`/`l`/`r` positions were all silently ignored. Only pie
 * (`chart-pie-labels.ts`) ever consulted `position`.
 *
 * @module chart-data-label-anchor
 */
import type { PptxChartData, PptxChartDataLabel, PptxChartDataLabelPosition, PptxChartSeries } from 'ooxml-core/pptx';
import type { ChartAnchorPoint, ChartFrameSize } from './chart-manual-layout.js';
/** A bar/column rectangle in the chart's pixel space. */
export interface LabelAnchorRect {
    x: number;
    y: number;
    width: number;
    height: number;
}
/** A resolved label anchor: where to draw it, and how to align text on it. */
export interface LabelAnchor {
    x: number;
    y: number;
    textAnchor: 'start' | 'middle' | 'end';
    dominantBaseline?: 'central';
}
/** This point's `c:dLbl` override, when the series declares one. */
export declare function findPointLabel(series: PptxChartSeries, pointIndex: number): PptxChartDataLabel | undefined;
/**
 * Cascade a data label's `c:dLblPos`: the per-point `c:dLbl` wins, then the
 * series-level `c:ser/c:dLbls`, then the chart-type-level `c:*Chart/c:dLbls`.
 * Mirrors the content-flag cascade in `chart-data-label-text.ts`'s
 * `resolveDataLabelContent`.
 */
export declare function resolveLabelPosition(chartData: PptxChartData, series: PptxChartSeries, pointIndex: number): PptxChartDataLabelPosition | undefined;
/**
 * Anchor a bar/column data label from its `c:dLblPos`.
 *
 * `rect` is the bar's own rectangle; `value` decides which end is the "value
 * end" for `inEnd`/`outEnd` on a signed axis (a negative bar's value end is
 * its bottom, not its top). Positions outside `CT_DLblPos`'s bar/column set
 * (`t`/`b`/`l`/`r`) fall through to the historical `outEnd`-style default, same
 * as an absent `position`, so an untouched chart renders byte-identically.
 */
export declare function resolveBarLabelAnchor(position: PptxChartDataLabelPosition | undefined, rect: LabelAnchorRect, value: number, orientation: 'vertical' | 'horizontal'): LabelAnchor;
/**
 * Anchor a line/area/scatter/bubble marker's data label from its `c:dLblPos`
 * (`t`/`b`/`l`/`r`/`ctr`; the bar-only `inBase`/`inEnd`/`outEnd` values fall
 * through to the historical "above the marker" default, matching PowerPoint's
 * own Format Data Labels list for these chart kinds).
 */
export declare function resolveMarkerLabelAnchor(position: PptxChartDataLabelPosition | undefined, point: ChartAnchorPoint, offset?: number): LabelAnchor;
/**
 * Full per-point placement pipeline for a bar/column label: resolve
 * `c:dLblPos`, anchor it on the bar rect, then shift by any per-point
 * `c:dLbl/c:layout` manual drag. `frame` is the chart element's own pixel box
 * (`layout.svgWidth` / `svgHeight` in every cartesian builder), which is what
 * a manual layout's fractional coordinates are measured against.
 * `defaultPosition` applies when no level authors a `c:dLblPos`: a stacked
 * segment passes `ctr`, PowerPoint's default (and `outEnd` is not offered
 * for stacked bars), while a clustered bar keeps the outside-end fallback.
 */
export declare function resolveBarLabelPlacement(chartData: PptxChartData, series: PptxChartSeries, pointIndex: number, rect: LabelAnchorRect, value: number, orientation: 'vertical' | 'horizontal', frame: ChartFrameSize, defaultPosition?: PptxChartDataLabelPosition): LabelAnchor;
/**
 * Full per-point placement pipeline for a line/area/scatter/bubble marker
 * label: resolve `c:dLblPos`, anchor it against the marker point, then shift
 * by any per-point `c:dLbl/c:layout` manual drag.
 *
 * @param defaultPosition - Position to use when nothing at any cascade level
 * authored a `c:dLblPos`. Line/scatter/bubble markers keep the historical
 * "above the point" default (`resolveMarkerLabelAnchor`'s own fallback
 * branch); a stock chart's close label defaults to `'r'` (right of the tick,
 * PowerPoint's own placement) instead, so this only needs to be passed by
 * callers wanting a different default.
 */
export declare function resolveMarkerLabelPlacement(chartData: PptxChartData, series: PptxChartSeries, pointIndex: number, point: ChartAnchorPoint, frame: ChartFrameSize, offset?: number, defaultPosition?: PptxChartDataLabelPosition): LabelAnchor;
//# sourceMappingURL=chart-data-label-anchor.d.ts.map