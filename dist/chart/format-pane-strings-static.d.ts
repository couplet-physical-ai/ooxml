import type { ChartFormatLocale } from './format-pane-locales/locales.js';
export declare const chartFormatStrings: (locale: ChartFormatLocale) => Readonly<Record<string, string>>;
export declare const loadChartFormatStrings: () => Promise<void>;
export declare const requestChartFormatStrings: (_locale: ChartFormatLocale, _ready: () => void) => void;
