import type { DocumentModel } from 'ooxml-core/docx';
import type { EditorView } from 'prosemirror-view';
import { type RulerGeometry } from './ruler.js';
/** The ruler geometry for the paragraph holding the selection, from the document's page attributes. */
export declare function rulerGeometry(view: EditorView, model: DocumentModel): RulerGeometry;
/** Redraws the ruler, if the View tab has it on, for the current selection and zoom. */
export declare function syncRuler(toolbar: HTMLElement, view: EditorView, model: DocumentModel): void;
