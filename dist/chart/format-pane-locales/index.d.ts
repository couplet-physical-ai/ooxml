import type { ChartFormatLocale } from './locales.js';
export { CHART_FORMAT_LOCALES, prefixChartFormatStrings, type ChartFormatLocale } from './locales.js';
/** `chartFormat.*` key -> caption, per locale. */
export declare const CHART_FORMAT_STRINGS: Readonly<Record<ChartFormatLocale, Readonly<Record<string, string>>>>;
