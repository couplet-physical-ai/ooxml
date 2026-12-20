/**
 * chart-series-line-style.ts: the stroke a line series is drawn with. Shared by
 * the line chart builder (`chart-cartesian-line-area.ts`) and the line lane of
 * a bar + line combo (`chart-combo-series.ts`), so both pick up the series'
 * own `c:spPr/a:ln` width and dash.
 *
 * @module chart-series-line-style
 */
import type { PptxChartData, PptxChartSeries } from 'ooxml-core/pptx';
import type { SvgPolyline } from './chart-view-model.js';
/**
 * Stroke width (px) and dash for one series line.
 *
 * The series' own `a:ln/@w` wins, then the chart style's
 * `cs:dataPointLine`/`cs:dataPoint` width, then 2.4px.
 */
export declare function seriesLineStroke(chartData: PptxChartData, series: PptxChartSeries): Pick<SvgPolyline, 'strokeWidth' | 'dashArray'>;
//# sourceMappingURL=chart-series-line-style.d.ts.map