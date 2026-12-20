import type { ChartFormatLocale } from './format-pane-locales/locales.js';
/** The captions of `locale` once the translations have loaded; English until then. */
export declare const chartFormatStrings: (locale: ChartFormatLocale) => Readonly<Record<string, string>>;
/** Loads every translation, once. A failed load keeps English and is retried on the next call. */
export declare function loadChartFormatStrings(): Promise<void>;
/**
 * Starts loading the translations when `locale` is not English and they have not loaded, and calls
 * `ready` once they have (a pane renders again).
 */
export declare function requestChartFormatStrings(locale: ChartFormatLocale, ready: () => void): void;
