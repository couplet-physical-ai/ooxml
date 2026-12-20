import { EDITOR_LOCALES, type LocalizationKey } from './localization-strings.js';
export type EditorLocale = (typeof EDITOR_LOCALES)[number];
/** A locale code a host may pass: a canonical code (autocompleted) or any BCP 47 tag such as `de-DE`. */
export type EditorLocaleInput = EditorLocale | (string & {});
export { EDITOR_LOCALES };
export type { LocalizationKey };
/** Table panel labels load together, including when the editor later changes locale. */
export declare function loadTableLocalization(): Promise<void>;
/**
 * Maps any BCP 47 tag to a supported display locale, falling back to English. Region variants
 * resolve to their language (`fr-CA`, `de-DE`, `es-MX`); `zh`, `zh-CN`, `zh-Hans` and `zh-SG` use
 * Simplified Chinese, while Traditional tags (`zh-TW`, `zh-HK`, `zh-Hant`) are unsupported.
 */
export declare function normalizeEditorLocale(value: string | null | undefined): EditorLocale;
export declare function translate(locale: EditorLocale, key: LocalizationKey): string;
/** Translates a `{name}` template key and fills its placeholders. */
export declare function translateTemplate(locale: EditorLocale, key: LocalizationKey, values: Record<string, string | number>): string;
export declare function translateUiText(root: HTMLElement, englishText: string): string;
export declare function formatWordCount(locale: EditorLocale, count: number): string;
export declare function formatPageStatus(locale: EditorLocale, current: number, total: number): string;
/** The display locale of the editor chrome that contains `element`. */
export declare function localeOf(element: Element): EditorLocale;
/** Translate literal UI labels in-place while retaining action data and current control state. */
export declare function localizeElement(root: HTMLElement, locale: EditorLocale): void;
/**
 * Finds a toolbar control by its English label (`aria-label`, or the original
 * label kept in `data-localearialabel` once translated). The editor looks up a
 * few dozen controls on every transaction, and an attribute selector scans the
 * whole toolbar each time, so the hit is remembered per root and reused while
 * it is still connected and still carries the label.
 */
export declare function findLocalizedControl<T extends HTMLElement>(root: ParentNode, label: string): T | null;
