/**
 * The shared VBA elements' own translations, in every display locale the products ship (English,
 * French, German, Spanish, Simplified Chinese, Japanese, Korean). The elements take a `locale`
 * and an optional `strings` override, so a product needs no dictionary entries of its own.
 *
 * @module vba/strings
 */
import { type VbaUiLocale } from './locale.js';
import { type VbaUiStringKey, type VbaUiStrings } from './en.js';
export { VBA_UI_LOCALES, vbaUiLocale, type VbaUiLocale } from './locale.js';
export type { VbaUiStringKey, VbaUiStrings } from './en.js';
export declare const VBA_UI_STRINGS: Readonly<Record<VbaUiLocale, VbaUiStrings>>;
/** The captions for `locale`, with a product's own `overrides` on top. */
export declare function vbaUiStrings(locale: string | null | undefined, overrides?: Partial<VbaUiStrings> | null): VbaUiStrings;
/** Fill `{name}` placeholders; an unknown placeholder stays as written. */
export declare function formatVbaString(template: string, values: Readonly<Record<string, string | number>>): string;
/** A translator over one locale: `t('run')`, `t('deleteMessage', { name })`. */
export type VbaTranslate = (key: VbaUiStringKey, values?: Readonly<Record<string, string | number>>) => string;
export declare function vbaTranslator(strings: VbaUiStrings): VbaTranslate;
