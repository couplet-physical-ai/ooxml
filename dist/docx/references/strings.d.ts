import { type EditorLocale, type LocalizationKey } from '../localization.js';
import type { ReferencesLabel } from '../locales/en-references.js';
export type ReferencesText = ReferencesLabel | LocalizationKey;
export declare function referencesText(locale: EditorLocale, key: ReferencesText): string;
