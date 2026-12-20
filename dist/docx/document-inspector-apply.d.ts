import type { EditorState, Transaction } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { type DocumentModel, type InspectionCategory } from 'ooxml-core/docx';
import type { DocumentInspectorHost } from './document-inspector-dialog.js';
/**
 * Inspect Document's Remove All as one undoable transaction: the changed body blocks are
 * replaced and every document attribute the removal changed (headers and footers, comments,
 * notes, properties) is set, so Undo brings all of it back. Null when nothing changes.
 */
export declare function documentInformationRemoval(state: EditorState, model: DocumentModel, categories: readonly InspectionCategory[]): Transaction | null;
/** Why a category cannot be removed now, or undefined when it can. */
export declare function removalBlocked(model: DocumentModel, category: InspectionCategory, editable: boolean): 'readOnly' | 'protected' | undefined;
/** The Document Inspector's Remove All, bound to the editor. */
export declare function inspectorActions(editor: {
    view(): EditorView | undefined;
    model(): DocumentModel;
    /** Read-only, collaborating or story-locking protection rules out every removal. */
    canEdit(): boolean;
    reportError(cause: unknown): void;
}): Omit<DocumentInspectorHost, 'model' | 'restoreFocus'>;
