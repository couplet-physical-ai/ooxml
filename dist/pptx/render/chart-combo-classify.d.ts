/**
 * chart-combo-classify.ts: per-series type classification + clustered-bar
 * geometry for the bar/line combo chart (`chart-combo.ts`), split out to keep
 * that file within the repo's ~300-LOC limit.
 *
 * `buildComboViewModel` used to hardcode "series 0 is the bar, every other
 * series is a line", ignoring the parser's own per-series
 * {@link PptxChartSeries.seriesChartType} (set for every series of a genuine
 * multi-container combo: `c:barChart`/`c:lineChart`/etc. each tag their own
 * `c:ser` entries). That made a 2-bar + 1-line combo render its second bar
 * series as a line, and a line-first combo (`c:lineChart` before `c:barChart`
 * in the source XML) render its bar series as a line too. Classifying by the
 * actual tag - falling back to the historical index-0-is-bar heuristic only
 * when no series carries a tag at all - fixes both without disturbing the
 * many existing combo fixtures/tests that never set `seriesChartType`.
 *
 * Area-typed combo series get their own "area" lane (filled polygon down to
 * the zero baseline, drawn by `appendAreaSeries` in `chart-combo-series.ts`),
 * matching PowerPoint's own bar+area combo rendering instead of degrading
 * them to a plain unfilled line.
 *
 * @module chart-combo-classify
 */
import type { PptxChartData, PptxChartSeries } from 'ooxml-core/pptx';
import type { PlotLayout, SvgRect, SvgText, ValueRange } from './chart-view-model.js';
export type ComboSeriesKind = 'bar' | 'line' | 'area';
/**
 * Which combo lane a series belongs to. Series 0 defaults to "bar" and every
 * other series defaults to "line" ONLY when the series carries no
 * `seriesChartType` tag at all (legacy/untagged combo data); a tagged series
 * always uses its own tag, regardless of position.
 */
export declare function classifyComboSeries(series: PptxChartSeries, index: number): ComboSeriesKind;
/** Original `chartData.series` indices split into the bar, line and area lanes. */
export declare function groupComboSeriesIndices(series: ReadonlyArray<PptxChartSeries>): {
    barIndices: number[];
    lineIndices: number[];
    areaIndices: number[];
};
/**
 * Clustered bar rects for an arbitrary subset of `chartData.series` (their
 * ORIGINAL indices, so colour/legend stay keyed to the whole series list, not
 * the subset). With exactly one index and no `c:gapWidth` this reduces to the
 * previous single-bar-per-category geometry byte-for-byte.
 */
export declare function computeComboBarCluster(barIndices: ReadonlyArray<number>, chartData: PptxChartData, catCount: number, layout: PlotLayout, primaryRange: ValueRange, secondaryRange: ValueRange | undefined, secondaryIndexes: ReadonlySet<number>, sourceIndices: ReadonlyArray<number>, xPositions?: ReadonlyArray<number>): SvgRect[];
/** Data labels for {@link computeComboBarCluster}'s rects, one call per bar-lane series. */
export declare function appendComboBarClusterLabels(barIndices: ReadonlyArray<number>, chartData: PptxChartData, layout: PlotLayout, catCount: number, primaryRange: ValueRange, secondaryRange: ValueRange | undefined, secondaryIndexes: ReadonlySet<number>, sourceIndices: ReadonlyArray<number>, labels: SvgText[], xPositions?: ReadonlyArray<number>): void;
//# sourceMappingURL=chart-combo-classify.d.ts.map