/**
 * The canonical English UI-string dictionary for pptx-viewer. None of the
 * React/Vue/Angular binding packages ship translations themselves - each
 * only calls its framework's translation function (react-i18next's `t()`,
 * vue-i18n's `t()`, ngx-translate's `TranslateService`/`translate` pipe)
 * against dotted `pptx.*` keys. The host app supplies the dictionary; this
 * module is that dictionary for the demos, shared so all three stay in sync
 * instead of drifting into three separate copies.
 */
export declare const translationsEn: Record<string, string>;
/**
 * Every key in the English dictionary. A new locale dictionary typed as
 * `Record<TranslationKey, string>` gets a compile error for any key it's
 * missing or misspells, so translation contributions stay complete without a
 * separate parity test.
 */
export type TranslationKey = keyof typeof translationsEn;
/**
 * Convert a dotted translation key to a human-readable label when no
 * explicit dictionary entry exists yet. Takes the last segment and converts
 * camelCase to Title Case, e.g. "pptx.slideSorter.zoomIn" -> "Zoom In".
 */
export declare function keyToLabel(key: string): string;
//# sourceMappingURL=translations-en.d.ts.map