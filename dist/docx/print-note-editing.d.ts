import type { DocumentModel } from 'ooxml-core/docx';
import type { EditorView } from 'prosemirror-view';
import type { NoteKind } from './note-commands.js';
import type { PartsController } from './parts-controller.js';
export interface PrintNoteHost {
    /** The `.dve-print-pages` element. */
    pages: HTMLElement;
    parts: Pick<PartsController, 'editNoteOnPage' | 'closeOpenStory'>;
    model(): DocumentModel;
    /** The body editor, which keeps the caret outside the note. */
    view(): EditorView | undefined;
    printActive(): boolean;
    /** `page` is the zero-based index of the page the open editor lives on. */
    holdLayout(held: boolean, page?: number): void;
    /** Mounts the page that holds a paragraph (virtualised documents). */
    showBlock(id: string, offset: number): void;
}
interface NoteRef {
    kind: NoteKind;
    id: string;
    /** Id of the note's first paragraph (where the automatic number mark sits). */
    firstId: string;
}
/** Paragraph id to owning note, for every footnote and endnote paragraph in the model. */
export declare function noteParagraphs(model: DocumentModel): Map<string, NoteRef>;
/** The note a body reference mark under `target` points at, when it is one. */
export declare function referenceUnder(view: EditorView, target: Element): {
    kind: NoteKind;
    id: string;
} | undefined;
/** Position just after the body reference to a note, with the id of its paragraph. */
export declare function referencePosition(view: EditorView, ref: {
    kind: NoteKind;
    id: string;
}): {
    pos: number;
    blockId: string;
    offset: number;
} | undefined;
/**
 * Notes on Print Layout pages. A press on a note's text opens the note's own editor over it with
 * the caret there; Escape, or a press anywhere else, returns to the body. Double-clicking a
 * reference mark in the body jumps to its note, and double-clicking the number in the note jumps
 * back to the reference, as in Word.
 */
export declare function attachPrintNoteEditing(host: PrintNoteHost): () => void;
export {};
