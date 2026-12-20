import type { DocumentModel } from 'ooxml-core/docx';
import type { EditorView } from 'prosemirror-view';
/** Word's Go To, as a panel under the Find menu: pick what to go to, then pick the item. */
export declare function openGoToPanel(anchor: HTMLElement, view: EditorView, model: DocumentModel, onClose: () => void): void;
