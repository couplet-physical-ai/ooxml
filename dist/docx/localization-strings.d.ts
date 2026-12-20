import { type LocaleStrings } from './locales/en.js';
export type { LocaleStrings, LocalizationKey } from './locales/en.js';
type TranslatedLocale = 'fr' | 'de' | 'es' | 'zh-CN';
type Dictionary = Partial<LocaleStrings>;
/**
 * Every display locale's strings, keyed by its canonical code. `en` defines the key set and is
 * always here; another language's table stays empty (English shows) until `loadEditorStrings`
 * has loaded its dictionary, so a page in English never downloads the translations. The tables are
 * the objects later lazy parts (Draw, Insert parts) add their strings to.
 */
export declare const strings: {
    readonly en: LocaleStrings;
} & Readonly<Record<TranslatedLocale, Dictionary>>;
/** Canonical codes of the supported display locales, in menu order. */
export declare const EDITOR_LOCALES: readonly ["en", "fr", "de", "es", "zh-CN"];
/** Whether `locale`'s dictionary is in `strings` (English always is). */
export declare function hasEditorStrings(locale: string): boolean;
/**
 * Loads one display language's dictionary into `strings`, once. Strings a lazy part added to the
 * table before it arrived are kept. A failed load leaves English and is retried on the next call.
 */
export declare function loadEditorStrings(locale: string): Promise<void>;
