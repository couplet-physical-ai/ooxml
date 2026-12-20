export declare const VBA_UI_LOCALES: readonly ['en', 'fr', 'de', 'es', 'zh-CN', 'ja', 'ko'];
export type VbaUiLocale = (typeof VBA_UI_LOCALES)[number];
/** The supported locale for a BCP 47 tag (`fr-CA` is `fr`, `zh-Hans` is `zh-CN`), else English. */
export declare function vbaUiLocale(locale: string | null | undefined): VbaUiLocale;
