import type { FindFormatCriteria, ReplaceFormatPatch } from 'ooxml-core/docx';
import { type EditorLocale } from './localization.js';
export interface FormatPickerHandle<T> {
    readonly element: HTMLElement;
    readonly summary: HTMLElement;
    value(): T | undefined;
    clear(): void;
    refreshSummary(locale: EditorLocale): void;
}
/** Builds one Format > Font / Paragraph / Style fieldset for either Find or Replace. */
export declare function createFormatPicker<T extends FindFormatCriteria | ReplaceFormatPatch>(kind: 'find' | 'replace', onChange: () => void, getStyles?: () => readonly string[]): FormatPickerHandle<T>;
