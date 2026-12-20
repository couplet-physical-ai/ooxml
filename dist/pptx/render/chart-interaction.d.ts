/**
 * chart-interaction.ts: framework-agnostic support for direct on-canvas chart
 * editing.
 *
 * The chart view-model engine tags data-mark primitives (bars, dots, slices,
 * series lines) with a `ChartPartRef`. This module is the other half of that
 * contract: it converts part refs to/from DOM `data-*` attributes so bindings
 * can hit-test via event delegation, inverts the value-axis projection so a
 * vertical drag maps back to a data value, and applies the resulting edits to
 * `PptxChartData` immutably so they flow through each binding's normal
 * update/history pipeline.
 *
 * Used by the React / Vue / Angular chart renderers in edit mode; rendering
 * stays untouched when a chart is not editable.
 *
 * @module chart-interaction
 */
import type { PptxChartData } from 'ooxml-core/pptx';
import type { PieDragGeometry } from './chart-interaction-pie.js';
import type { RadarDragGeometry } from './chart-interaction-radar.js';
import type { StackedDragGeometry } from './chart-interaction-stacked.js';
import type { ChartPartRef, ChartValueDrag, SupportedChartKind, ValueRange } from './chart-view-model.js';
/** Attribute carrying the part role ('dataPoint' | 'series' | 'title'). */
export declare const CHART_PART_ATTR = "data-chart-part";
/** Attribute carrying the series index of a tagged mark. */
export declare const CHART_PART_SERIES_ATTR = "data-chart-series";
/** Attribute carrying the point/category index of a tagged mark. */
export declare const CHART_PART_POINT_ATTR = "data-chart-point";
/** Attribute record for a tagged mark, spreadable onto an SVG node. */
export declare function chartPartToAttrs(part: ChartPartRef): Record<string, string>;
/** Minimal structural view of a DOM element for hit-testing (no DOM lib dependency). */
export interface ChartPartElement {
    getAttribute(qualifiedName: string): string | null;
    closest(selectors: string): ChartPartElement | null;
}
/** Recover a `ChartPartRef` from a tagged element's attributes. */
export declare function chartPartFromElement(el: ChartPartElement | null): ChartPartRef | null;
/**
 * Resolve the chart part under an event target by walking up to the nearest
 * tagged ancestor. Accepts the raw `event.target` (unknown) and returns null
 * for anything that is not an element inside a tagged mark.
 */
export declare function findChartPartTarget(target: unknown): ChartPartRef | null;
/** Structural equality for (possibly null) part refs. */
export declare function isSameChartPart(a: ChartPartRef | null, b: ChartPartRef | null): boolean;
/**
 * Inverse of `valueToY`: map a Y coordinate (view-box units) back to a data
 * value. Mirrors the linear and logarithmic branches of the forward mapping.
 */
export declare function valueFromY(y: number, range: ValueRange, topY: number, bottomY: number): number;
/**
 * Round a dragged value to a step two orders of magnitude below the axis span,
 * so drags produce human-scale numbers (span 0..500 snaps to whole units,
 * 0..5 to 0.05) instead of 14-decimal floats.
 */
export declare function roundDragValue(value: number, range: ValueRange): number;
/**
 * Convert a target SHARE (0..1, exclusive) of a whole back to an absolute
 * value, holding every other part's absolute value (`otherAbsSum`) fixed:
 * `share = value / (value + otherAbsSum)` solved for `value`. Used by both a
 * dragged pie/doughnut slice's angle share and a dragged percentStacked
 * segment's percent share, so the two renormalise identically. `share` is
 * clamped short of 1 so a lone part (no others to renormalise against) still
 * returns a finite, monotonically increasing value instead of Infinity.
 */
export declare function shareToValue(share: number, otherAbsSum: number): number;
/**
 * Value for a dragged data point at `viewY` (view-box units), using the
 * secondary range when the part's series is mapped to the secondary axis.
 */
export declare function dragValueForPart(viewY: number, drag: ChartValueDrag, seriesIndex: number): number;
/**
 * Y coordinate (view-box units) where a data point's value currently sits.
 * Drags anchor here so the value tracks the pointer's MOVEMENT rather than
 * jumping to the pointer's absolute position when the user grabs the middle
 * of a bar.
 */
export declare function dragAnchorViewY(value: number, drag: ChartValueDrag, seriesIndex: number): number;
/**
 * Return a copy of `chartData` with one point's value replaced. Returns the
 * input unchanged when the series or point index is out of range.
 */
export declare function withChartPointValue(chartData: PptxChartData, seriesIndex: number, pointIndex: number, value: number): PptxChartData;
/**
 * Return a copy of `chartData` with the title replaced. A non-empty title
 * turns the title on; an empty one turns it off (matching PowerPoint, where
 * clearing the title hides it).
 */
export declare function withChartTitle(chartData: PptxChartData, title: string): PptxChartData;
/**
 * Drag geometry for a mark kind `ChartValueDrag` cannot describe (no single
 * vertical value axis): a pie/doughnut slice, a radar vertex, or one segment
 * of a stacked/percentStacked bar/line/area. `kind` is a discriminant, not the
 * chart's own `SupportedChartKind` (`bar`/`line`/`area` all resolve to
 * `'stackedSegment'` since they share the same running-sum math).
 */
export type ChartMarkDragGeometry = ({
    kind: 'pie';
} & PieDragGeometry) | ({
    kind: 'radar';
} & RadarDragGeometry) | ({
    kind: 'stackedSegment';
} & StackedDragGeometry);
/**
 * Resolve a mark drag's geometry for the given chart kind and part, or `null`
 * when that kind/part combination has no drag meaning (e.g. a clustered bar,
 * which uses `ChartValueDrag`/`dragValueForPart` instead).
 */
export declare function buildChartMarkDragGeometry(params: {
    kind: SupportedChartKind;
    element: {
        width: number;
        height: number;
    };
    chartData: PptxChartData;
    categoryLabels: ReadonlyArray<string>;
    seriesIndex: number;
    pointIndex: number;
}): ChartMarkDragGeometry | null;
/**
 * New value for a dragged mark, dispatched by the geometry's own `kind`. This
 * is the single entry point every binding's pointer handler calls; each kind's
 * actual math lives in its own `chart-interaction-*.ts` sibling.
 */
export declare function resolveChartDragValue(geometry: ChartMarkDragGeometry, pointer: {
    x: number;
    y: number;
}): number;
//# sourceMappingURL=chart-interaction.d.ts.map