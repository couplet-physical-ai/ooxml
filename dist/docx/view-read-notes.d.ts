import type { DocumentModel, Note } from 'ooxml-core/docx';
import type { Node } from 'prosemirror-model';
import { type EditorView } from 'prosemirror-view';
import { type EditorLocale } from './localization.js';
export interface ReadNoteReference {
    pos: number;
    kind: 'footnote' | 'endnote';
    id: string;
    label: string;
}
/** Every footnote and endnote reference in the body, in document order. */
export declare function readNoteReferences(doc: Node): ReadNoteReference[];
export declare function findReadNote(model: DocumentModel, reference: ReadNoteReference): Note | undefined;
export declare const noteTitle: (locale: EditorLocale, reference: ReadNoteReference) => string;
/**
 * Read Mode shows a note in a callout when its reference is clicked or activated with Enter or
 * Space, as Word's Read Mode does; Escape or Back to text closes it and returns to the reference.
 */
export declare function mountReadNotes(frame: HTMLElement, locale: () => EditorLocale, model: () => DocumentModel): {
    /** Closes an open callout and returns to its reference; true when one was open. */
    escape(): boolean;
    /** Handles Enter and Space on a focused reference before Read Mode pages with Space. */
    keydown(event: KeyboardEvent): boolean;
    sync(next: EditorView | undefined): void;
    dispose(): void;
};
