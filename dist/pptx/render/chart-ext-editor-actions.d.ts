/**
 * chart-ext-editor-actions.ts: editor-facing actions for the three
 * previously passthrough-only chart15 extension families (limitations.md
 * "Office chart extensions" row):
 *
 * - {@link hideChartSeries} / {@link restoreFilteredSeries}: PowerPoint's
 *   "Chart Filters" series toggle (`c15:filteredBarSeries` et al, modelled
 *   as {@link PptxChartData.filteredSeries} in core). Restoring a series
 *   whose own cached name/categories were empty (the auto-generated-title
 *   case) falls back to `c15:filteredSeriesTitle`/`filteredCategoryTitle`
 *   (`chartData.filteredSeriesTitle`/`filteredCategoryTitle`), which exist
 *   for exactly this scenario.
 * - {@link setDataLabelsRangeCache}: edits one cached label string of a
 *   series' `c15:datalabelsRange` ("Value From Cells"), keeping the range
 *   formula itself untouched (core re-derives `c15:dlblRangeCache` on save,
 *   see `chart-data-labels-range.ts`).
 *
 * Every function is a pure decision function returning a new `PptxChartData`
 * (or `null` when the edit does not apply), so each binding's chart editor
 * only has to map user intent onto these calls.
 *
 * @module render/chart-ext-editor-actions
 */
import type { PptxChartData, PptxChartSeries } from 'ooxml-core/pptx';
/**
 * Hide a currently-visible series (PowerPoint's Chart Filters "uncheck a
 * series"): moves it out of {@link PptxChartData.series} into
 * {@link PptxChartData.filteredSeries}, keeping its data and identity. The
 * chart must keep at least one visible series.
 *
 * Keep the series' c:idx and its independent c:order. In a deck saved by
 * PowerPoint, a hidden series can have the last index and still appear in
 * the middle of the Chart Filters list.
 */
export declare function hideChartSeries(data: PptxChartData, seriesIndex: number): PptxChartData | null;
/**
 * Restore a series PowerPoint's Chart Filters hid (the reverse of
 * {@link hideChartSeries}): moves it from {@link PptxChartData.filteredSeries}
 * back into {@link PptxChartData.series} at its stored plot position (not always appended
 * last, which used to leave a restored series permanently reordered to the
 * end of the chart, its legend, and its plot/stacking order). When the
 * filtered entry itself carries no cached name (PowerPoint auto-generated
 * one, e.g. "Series 3"), falls back to {@link PptxChartData.filteredSeriesTitle};
 * when it carries no cached categories, falls back to
 * {@link PptxChartData.filteredCategoryTitle} or the chart's current
 * categories.
 */
export declare function restoreFilteredSeries(data: PptxChartData, filteredIndex: number): PptxChartData | null;
/**
 * Edit one cached label string of a series' `c15:datalabelsRange` ("Value
 * From Cells"). `pointIndex` is padded with empty strings if it falls beyond
 * the current cache length. The range formula (`dataLabelsRange.formula`)
 * is left untouched: only the cache PowerPoint shows without the source
 * workbook changes. Returns the ORIGINAL series unchanged (not `null`) when
 * it has no `dataLabelsRange` to edit, so a caller can always assign the
 * result.
 */
export declare function setDataLabelsRangeCache(series: PptxChartSeries, pointIndex: number, text: string): PptxChartSeries;
//# sourceMappingURL=chart-ext-editor-actions.d.ts.map