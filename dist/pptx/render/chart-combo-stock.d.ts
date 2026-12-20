/**
 * View-model builders for combo and stock chart kinds.
 *
 * Ported from:
 *   packages/react/src/viewer/utils/chart-waterfall-combo.tsx  (renderComboChart)
 *   packages/react/src/viewer/utils/chart-stock.tsx             (renderStockChart)
 *
 * All functions here are pure TypeScript with zero Angular dependencies.
 * The component consumes a single `ChartViewModel` (same contract as the
 * helpers in chart-renderer-helpers.ts) that is the projection of a
 * `ChartPptxElement` -> SVG primitives.
 *
 * Combo charts:
 *   series[0]   → bar/column rectangles  (one per category)
 *   series[1…N] → line + dots            (one polyline + N circles per series)
 *
 * Stock charts (HLC / OHLC):
 *   3-series HLC  → series: High, Low, Close. A vertical hi-lo wick, no body,
 *     plus a short close tick (PowerPoint has no `c:upDownBars` on HLC).
 *   4-series OHLC → series: Open, High, Low, Close. The wick plus a candle
 *     body from open to close, filled from `c:upDownBars` (see
 *     `chart-stock-candles.ts`; never a hardcoded up/down colour).
 *
 * @module chart-combo-stock
 */
import type { PptxChartData, PptxElement } from 'ooxml-core/pptx';
import type { ChartViewModel } from './chart-view-model.js';
export { buildComboViewModel } from './chart-combo.js';
/**
 * Build a `ChartViewModel` for a stock (HLC / OHLC) candlestick chart.
 *
 * Series layout convention (mirrors the React renderer):
 *   3-series: series[0] = High, series[1] = Low, series[2] = Close
 *   4-series: series[0] = Open, series[1] = High, series[2] = Low, series[3] = Close
 *
 * The wick/tick/body geometry itself lives in `chart-stock-candles.ts`
 * (shared with the price portion of a volume+stock combo); this builder only
 * resolves the series slots, axes, legend and overlay depth around it.
 *
 * @param element        - The chart element providing width/height.
 * @param chartData      - Parsed chart data including series and style.
 * @param categoryLabels - Ordered category axis labels.
 * @returns A fully assembled `ChartViewModel` ready for the template.
 */
export declare function buildStockViewModel(element: PptxElement, chartData: PptxChartData, categoryLabels: ReadonlyArray<string>): ChartViewModel;
//# sourceMappingURL=chart-combo-stock.d.ts.map