import type { EquationReadOnlyReason } from 'ooxml-core/math';
import { type EditorLocale, type LocalizationKey } from './localization.js';
export declare const NO_LINEAR: LocalizationKey;
export declare const READ_ONLY: Record<EquationReadOnlyReason, LocalizationKey>;
/** The editor's accessible name and, for a paragraph with several equations, "Equation 2 of 3". */
export declare function editorLabel(locale: EditorLocale, part: number, parts: number): {
    name: string;
    part: string;
};
