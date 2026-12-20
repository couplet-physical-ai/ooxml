import type { EditorView } from 'prosemirror-view';
import { type EditorLocale } from './localization.js';
export interface DocumentCounts {
    words: number;
    charactersWithSpaces: number;
    charactersWithoutSpaces: number;
    paragraphs: number;
}
/** Counts the selection when there is one, else the whole document, as Word's Word Count does. */
export declare function documentCounts(view: EditorView, language?: string): DocumentCounts;
/** Closes the word count panel, if one is open (inside `scope`, when given). */
export declare function closeWordCount(scope?: Node): void;
/** Shows the counts beside the ribbon or status-bar control that opened them. */
export declare function showWordCount(anchor: HTMLElement, view: EditorView, locale?: EditorLocale, language?: string, root?: Node): void;
