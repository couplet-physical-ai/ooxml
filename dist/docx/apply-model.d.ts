import type { DocumentModel } from 'ooxml-core/docx';
import type { Transaction } from 'prosemirror-state';
import type { EditorCore } from './editor-core.js';
/** Read only after ProseMirror has accepted the transaction against the mounted model. */
export declare const modelForAcceptedEdit: (transaction: Transaction) => DocumentModel | undefined;
/**
 * Shows `model` in the mounted view as one change (see `applyDocumentModel`). False when the
 * editor's guards refused it (Restrict Editing, a table whose structure is locked): nothing changed.
 */
export declare function applyModelEdit(core: EditorCore, model: DocumentModel): boolean;
