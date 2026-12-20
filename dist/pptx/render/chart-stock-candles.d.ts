import type { PptxChartData, PptxChartSeries } from 'ooxml-core/pptx';
import type { PlotLayout, SvgPrimitive, SvgText, ValueRange } from './chart-view-model.js';
/** The resolved price series for one candle group, in OOXML stock-series order. */
export interface StockCandleSeries {
    /** Present only for OHLC; its absence is what selects the HLC (tick) rendering. */
    open?: PptxChartSeries;
    high: PptxChartSeries;
    low: PptxChartSeries;
    close: PptxChartSeries;
    /** `close`'s index within `chartData.series`, for its own colour and data-point tagging. */
    closeIndex: number;
}
/**
 * Build the wick + (tick or body) primitives for every category. `range` and
 * `xPositions` are the caller's own axis placement, so this same function
 * serves a standalone stock chart (primary axis) and a volume-combo's price
 * series (typically the secondary axis) alike.
 */
export declare function computeStockCandlePrimitives(seriesSet: StockCandleSeries, chartData: PptxChartData, layout: PlotLayout, range: ValueRange, catCount: number, sourceIndices: ReadonlyArray<number>, xPositions: ReadonlyArray<number> | undefined): SvgPrimitive[];
/** One `chartData.series` entry tagged `seriesChartType: 'stock'` (combo charts only). */
export interface ComboStockSeriesEntry {
    series: PptxChartSeries;
    index: number;
}
/**
 * Pick out a combo chart's stock-tagged series (a volume+stock combo writes
 * `c:barChart` for the volume bar and `c:stockChart` for the HLC/OHLC price
 * series; the loader tags the latter with `seriesChartType: 'stock'`), in
 * their original `chartData.series` order.
 */
export declare function findComboStockSeries(series: ReadonlyArray<PptxChartSeries>): ComboStockSeriesEntry[];
/**
 * Build the candle geometry AND close-value data labels for a combo chart's
 * stock-tagged series (the volume bar is rendered separately by the caller).
 * Mirrors `buildStockViewModel`'s own candle + label loop so a volume+stock
 * combo matches a standalone stock chart pixel-for-pixel modulo axis choice.
 */
export declare function computeComboStockOverlay(stockEntries: ReadonlyArray<ComboStockSeriesEntry>, chartData: PptxChartData, layout: PlotLayout, range: ValueRange, catCount: number, sourceIndices: ReadonlyArray<number>, xPositions: ReadonlyArray<number> | undefined): {
    primitives: SvgPrimitive[];
    dataLabels: SvgText[];
};
//# sourceMappingURL=chart-stock-candles.d.ts.map