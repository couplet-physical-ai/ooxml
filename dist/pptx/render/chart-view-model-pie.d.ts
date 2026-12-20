/**
 * chart-view-model-pie.ts: the fallback (unsupported / empty) and pie /
 * doughnut view-model builders. Split out of `chart-view-model.ts`, which
 * re-exports `buildFallbackViewModel`.
 *
 * @module chart-view-model-pie
 */
import type { PptxChartData, PptxChartSeries, PptxElement } from 'ooxml-core/pptx';
import type { PieLabelContent } from './chart-pie-labels.js';
import type { ChartViewModel } from './chart-view-model-types.js';
export declare function buildFallbackViewModel(width: number, height: number, label: string): ChartViewModel;
export declare function buildPieViewModel(element: PptxElement, chartData: PptxChartData, categoryLabels: ReadonlyArray<string>, isDoughnut: boolean): ChartViewModel;
/**
 * The text of a pie's data label (`c:showPercent`, `c:showCatName`, `c:separator`, a rich
 * override) with its per-point font, or `undefined` for a deleted label.
 */
export declare function pieLabelContent(chartData: PptxChartData, pieSeries: PptxChartSeries, percentBase: number): (pointIndex: number, value: number) => PieLabelContent | undefined;
/**
 * A pie's title and its legend of slice colours (`sliceFill`), placed in a
 * `svgWidth x svgHeight` view.
 */
export declare function pieChrome(chartData: PptxChartData, categoryLabels: ReadonlyArray<string>, svgWidth: number, svgHeight: number, sliceFill?: (pointIndex: number) => string): Pick<ChartViewModel, 'title' | 'titleX' | 'titleY' | 'gridlines' | 'axisLabels' | 'zeroLine' | 'categoryLabels' | 'legend' | 'legendX' | 'legendY' | 'legendAnchor'>;
//# sourceMappingURL=chart-view-model-pie.d.ts.map