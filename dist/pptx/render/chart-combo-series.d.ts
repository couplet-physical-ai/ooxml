/**
 * chart-combo-series.ts: per-series primitive/label builders for the combo
 * (bar + line) chart, split out of `chart-combo.ts` to keep that file within
 * the repo's ~300-LOC limit.
 *
 * @module chart-combo-series
 */
import type { PptxChartData, PptxChartSeries } from 'ooxml-core/pptx';
import type { LabelAnchor } from './chart-data-label-anchor.js';
import type { PlotLayout, SvgPrimitive, SvgText, ValueRange } from './chart-view-model.js';
/**
 * A combo data label, built like the bar and line builders' labels: text from
 * the `c:dLbls` flags and number format, font from the label `txPr`.
 * `undefined` when the flags leave nothing to show.
 */
export declare function comboDataLabel(chartData: PptxChartData, series: PptxChartSeries, pointIndex: number, value: number, anchor: LabelAnchor): SvgText | undefined;
/** Bar-series data labels, honouring `c:dLblPos` and any per-point manual drag. */
export declare function appendBarLabels(series: PptxChartSeries, chartData: PptxChartData, layout: PlotLayout, catCount: number, range: ValueRange, sourceIndices: ReadonlyArray<number>, labels: SvgText[], xPositions?: ReadonlyArray<number>): void;
/** One combo line-series' polyline + markers + data labels. */
export declare function appendLineSeries(series: PptxChartSeries, seriesIndex: number, chartData: PptxChartData, layout: PlotLayout, range: ValueRange, barGroupWidth: number, sourceIndices: ReadonlyArray<number>, primitives: SvgPrimitive[], dataLabels: SvgText[], xPositions?: ReadonlyArray<number>): void;
/**
 * One combo area-series' filled polygon (down to the zero baseline) + outline
 * + markers + data labels, matching PowerPoint's bar+area combo rendering
 * instead of degrading a `c:areaChart` combo member to an unfilled line.
 * Clustered only (no stacking lane exists in a combo chart).
 */
export declare function appendAreaSeries(series: PptxChartSeries, seriesIndex: number, chartData: PptxChartData, layout: PlotLayout, range: ValueRange, barGroupWidth: number, sourceIndices: ReadonlyArray<number>, primitives: SvgPrimitive[], dataLabels: SvgText[], xPositions?: ReadonlyArray<number>): void;
//# sourceMappingURL=chart-combo-series.d.ts.map