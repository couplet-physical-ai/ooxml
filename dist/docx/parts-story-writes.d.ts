import type { Block, DocumentModel } from 'ooxml-core/docx';
import type { EditorState, Transaction } from 'prosemirror-state';
import type { HeaderFooterSlotName } from './header-footer-editor.js';
import type { NoteKind } from './note-commands.js';
/** Replaces footnotes' or endnotes' blocks, by note id. */
export declare function notesTransaction(state: EditorState, model: DocumentModel, kind: NoteKind, blocks: ReadonlyMap<string, Block[]>): Transaction;
/** Adds the step that stores notes' new blocks to `tr`; returns the model it leaves. */
export declare function writeNotes(tr: Transaction, model: DocumentModel, kind: NoteKind, blocks: ReadonlyMap<string, Block[]>): DocumentModel;
/** Applies header/footer blocks to every section slot that shares the edited part. */
export declare function headerFooterTransaction(state: EditorState, source: DocumentModel, kind: 'headers' | 'footers', slot: HeaderFooterSlotName, sectionIndex: number, blocks: Block[]): Transaction;
/**
 * Adds the steps that store a header or footer's new blocks, in every section slot that shares
 * the part, to `tr`; returns the model it leaves, so several writes can share one transaction.
 */
export declare function writeHeaderFooter(tr: Transaction, source: DocumentModel, kind: 'headers' | 'footers', slot: HeaderFooterSlotName, sectionIndex: number, blocks: Block[]): DocumentModel;
/** The story key (`findStoryKey`) of the header or footer a section shows in `slot`. */
export declare function headerFooterStoryKey(model: DocumentModel, kind: 'headers' | 'footers', slot: HeaderFooterSlotName, sectionIndex: number): string;
