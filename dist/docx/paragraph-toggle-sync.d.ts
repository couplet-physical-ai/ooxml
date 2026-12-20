import type { DocumentModel } from 'ooxml-core/docx';
import type { EditorView } from 'prosemirror-view';
/**
 * Reflects the selection in the toggle-style Home buttons: which alignment applies (only when every
 * selected paragraph agrees), whether the selection is a bulleted or numbered list, and which
 * clipboard commands have something to act on.
 */
export declare function syncParagraphToggles(toolbar: HTMLElement, view: EditorView, model: DocumentModel): void;
