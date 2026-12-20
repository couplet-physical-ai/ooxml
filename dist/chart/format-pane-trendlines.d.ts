/**
 * The Trendlines sections of a series' Format pane: one section per trendline of the series, an
 * Add trendline choice, and the intents their fields send. The first trendline's fields keep the
 * ids `trendline.<option>`; a later one's are `trendline.<n>.<option>` (n from 1), so each field
 * edits exactly the trendline it shows and leaves the others as they are.
 *
 * @module chart/format-pane-trendlines
 */
import type { ChartEditIntent, ChartTrendline } from 'ooxml-core/chart';
import type { ChartFormatField, ChartFormatFieldValue, ChartFormatSection } from './format-pane-types.js';
export declare const CHART_TRENDLINE_TYPES: readonly [readonly ['linear', 'Linear'], readonly ['exp', 'Exponential'], readonly ['log', 'Logarithmic'], readonly ['poly', 'Polynomial'], readonly ['power', 'Power'], readonly ['movingAvg', 'Moving average']];
export declare const chartFormatNumberField: (id: string, key: string, fallback: string, value: number | '', min: number, max: number) => ChartFormatField;
/** One section per trendline (the first titled Trendlines), then Add trendline. */
export declare function chartTrendlineSections(trends: readonly ChartTrendline[]): ChartFormatSection[];
/** The intent of a `trendline.*` field; null for a value or trendline the series does not take. */
export declare function chartTrendlineFieldIntent(trends: readonly ChartTrendline[], seriesIndex: number, field: string, value: ChartFormatFieldValue): ChartEditIntent | null;
