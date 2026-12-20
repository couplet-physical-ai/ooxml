import type { EditorView } from 'prosemirror-view';
import { type DocumentModel } from 'ooxml-core/docx';
/**
 * Lets `view` resolve table changes read from a file. The editor rebuilds some cell properties
 * (shading) from the host model, so the resolved table also replaces the model's before the
 * transaction is dispatched.
 */
export declare function registerTableRevisionResolver(view: EditorView, getModel: () => DocumentModel, setModel: (model: DocumentModel) => void): void;
/**
 * Lets `view` resolve tracked cell insertions, deletions and merges: the table as the transaction
 * left it is resolved in the model and drawn again (a table left without rows goes).
 */
export declare function registerCellMarkResolver(view: EditorView, getModel: () => DocumentModel, setModel: (model: DocumentModel) => void): void;
