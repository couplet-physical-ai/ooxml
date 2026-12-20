import type { ChartFormatTranslate } from './format-pane-common.js';
import { type ChartFormatLocale } from './format-pane-locales/locales.js';
/** A supported pane locale for any BCP 47 tag (`fr-CA` is French), English otherwise. */
export declare const chartFormatLocale: (value: string | null | undefined) => ChartFormatLocale;
/**
 * Translates `chartFormat.*` captions for `locale`. `override` (a product's translator) wins
 * where it knows the key, that is where it returns neither the key nor an empty string.
 */
export declare function chartFormatTranslator(locale: string | null | undefined, override?: ChartFormatTranslate): ChartFormatTranslate;
