import { Plugin } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { type DocumentModel, type Note, type NoteConversionPlan, type NoteSelection, type Paragraph } from 'ooxml-core/docx';
export type NoteKind = 'footnote' | 'endnote';
/**
 * The next free note id: Word numbers user notes from 1 (separators use -1 and 0). `reserved`
 * holds the ids of the special notes the model keeps apart, such as a continuation notice that
 * Word saves as id 1, so a new note never takes over their element.
 */
export declare function nextNoteId(notes: Note[] | undefined, reserved?: Iterable<string>): string;
/** Create the reference and number mark together, reserving ids of separator stories. */
export declare function createNote(model: DocumentModel, kind: NoteKind, body?: Paragraph[]): {
    readonly key: "endnotes" | "footnotes";
    readonly note: Note;
    readonly format: string;
};
/** Insert a note and its superscript reference as a single edit. */
export declare function insertNote(view: EditorView, model: DocumentModel, kind: NoteKind): {
    model: DocumentModel;
    id: string;
};
/** The note reference touching the caret (a right-click beside it), or undefined. */
export declare function noteReferenceAtSelection(view: EditorView): {
    kind: NoteKind;
    id: string;
} | undefined;
/**
 * Word's Convert Notes and "Convert to Endnote/Footnote": moves the selected notes to the other
 * part and retargets their references in one undoable transaction. `reservedIds` are the ids
 * each part holds on disk, so a moved note never takes over a deleted note's element.
 */
export declare function convertNotesInView(view: EditorView, model: DocumentModel, selection: NoteSelection, reservedIds?: Partial<Record<NoteKind, Iterable<string>>>): NoteConversionPlan;
/** Keeps note reference numbers in document order, as Word renumbers notes after every change. */
export declare function noteNumberingPlugin(): Plugin;
