import type { DocumentModel } from 'ooxml-core/docx';
import type { EditorView } from 'prosemirror-view';
import type { HeaderFooterContext } from './header-footer-ribbon.js';
/** An empty story can be opened without adding a part until the user edits it. */
export declare function storyPreview(model: DocumentModel, context: HeaderFooterContext | undefined): DocumentModel;
export declare function selectSectionStart(view: EditorView, model: DocumentModel, index: number): void;
