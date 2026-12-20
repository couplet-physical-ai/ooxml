import type { Block, Note, TextRun } from 'ooxml-core/docx';
import { type InlineEditorOptions } from './header-footer-editor.js';
import type { NoteKind } from './note-commands.js';
export interface NoteEditingOptions {
    editor?: InlineEditorOptions;
    note(kind: NoteKind, id: string): Note | undefined;
    change(kind: NoteKind, id: string, blocks: Block[]): void;
    editable(): boolean;
}
/** Splits off the note's automatic number mark so it can't be edited away. */
export declare function withoutMark(blocks: Block[]): {
    editable: Block[];
    mark?: TextRun;
};
export declare function withMark(blocks: Block[], mark: TextRun | undefined): Block[];
/** Double-click a footnote or endnote to edit its text in place. */
export declare function attachNoteEditing(root: HTMLElement, options: NoteEditingOptions): void;
