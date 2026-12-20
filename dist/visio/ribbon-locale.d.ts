export declare const VISIO_LOCALES: readonly ['en', 'de', 'es', 'fr', 'zh-CN'];
export type VisioLocale = (typeof VISIO_LOCALES)[number];
type Dictionary = Readonly<Record<string, string>>;
/**
 * Every dictionary, English first: its keys are the contract the other locales must meet. Another
 * language reads as English until `loadVisioRibbonStrings` has loaded it, so an English page never
 * downloads the translations.
 */
export declare const VISIO_RIBBON_STRINGS: Readonly<Record<VisioLocale, Dictionary>>;
/** Whether `locale`'s dictionary has loaded (English always has). */
export declare function hasVisioRibbonStrings(locale: VisioLocale): boolean;
/** Loads one language's ribbon dictionary, once; a failed load keeps English and is retried. */
export declare function loadVisioRibbonStrings(locale: VisioLocale): Promise<void>;
/** Maps any BCP 47 tag to a supported locale (`de-AT` is German, `zh-Hans` Chinese), else English. */
export declare function normalizeVisioLocale(value: string | null | undefined): VisioLocale;
/**
 * The English ribbon wording `text` in `locale`. Tooltips are `label (shortcut)`, `label: reason`
 * and `label: not available yet. reason`; anything unknown stays English.
 */
export declare function translateRibbonText(locale: VisioLocale, text: string): string;
export {};
