import type { EditorView } from 'prosemirror-view';
import { type DocumentModel } from 'ooxml-core/docx';
import { type EditorLocale } from './localization.js';
/** The character style (`w:rStyle`) at the start of the selection, or '' when none applies. */
export declare function characterStyleAtSelection(view: EditorView): string;
/** Applies (or with '' removes) a character style on the selection, or for the next typed text. */
export declare function applyCharacterStyle(view: EditorView, styleId: string, model?: DocumentModel): boolean;
/**
 * Keeps a "Character style" select beside the paragraph style picker. Changes are raised as a
 * `characterStyle` ribbon action so the editor applies them to its current view.
 */
export declare function syncCharacterStylePicker(toolbar: HTMLElement, view: EditorView, model: DocumentModel, locale: EditorLocale): void;
