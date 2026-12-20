/**
 * chart-overlays-trendline.ts: public `computeTrendlinePrimitives` API,
 * turning each series' `computeTrendlinePoints` fit into `SvgPrimitive[]`.
 * Split out of chart-overlays.ts to keep that module under the repo's
 * file-size guideline.
 *
 * Ported / adapted from:
 *   packages/react/src/viewer/utils/chart-trendlines.tsx (regression engine)
 *   packages/shared/src/render/chart-trendlines.ts (shared port)
 *
 * @module chart-overlays-trendline
 */
import type { PptxChartData } from 'ooxml-core/pptx';
import type { PlotLayout, SvgPrimitive, ValueRange } from './chart-view-model.js';
/**
 * Build `SvgPrimitive[]` for all trendlines declared by every series in
 * `chartData`. Returns an empty array when no series declares a trendline.
 *
 * Each trendline produces:
 *   - one `SvgPath` (dashed polyline in the series / trendline colour,
 *     honouring the trendline's own `c:spPr` dash style and width), and
 *   - optionally one `SvgText` per label line (the equation, then R-squared
 *     on its OWN line below it, matching PowerPoint's own two-line label
 *     rather than one line joined with a separator).
 *
 * A scatter chart's series fits (and draws) against its own real `c:xVal`
 * data; every other cartesian kind fits against the category position
 * (1-based, Excel's own convention), never a bare 0-based array index. See
 * `chart-overlays-trendline-fit.ts`.
 *
 * @param chartData  Full parsed chart data.
 * @param catCount   Number of categories (x-slots), e.g. `chartData.categories.length || 1`.
 * @param layout     Plot-area bounding box from `computePlotLayout`.
 * @param range      Value-axis range from `computeValueRange` / `computeStackedValueRange`.
 * @param mode       `'bar'` for bar/column, `'line'` for line/area/scatter.
 * @param colorPalette  Optional resolved palette (same as passed to `seriesColor`).
 */
export declare function computeTrendlinePrimitives(chartData: PptxChartData, catCount: number, layout: PlotLayout, range: ValueRange, mode?: 'line' | 'bar', colorPalette?: readonly string[]): SvgPrimitive[];
//# sourceMappingURL=chart-overlays-trendline.d.ts.map