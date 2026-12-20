import { Plugin } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
import { type DocumentModel, sectionsOf } from 'ooxml-core/docx';
import { type EditorLocale } from './localization.js';
export { sectionsOf };
/** The section containing the selection (Word applies page setup to the current section). */
export declare function currentSectionIndex(view: EditorView, model: DocumentModel): number;
export { setColumns, setLineNumbering, setMargins, setOrientation, setPageNumbering, setTitlePage, setVerticalAlign, withSection, } from 'ooxml-core/docx';
/**
 * Word's Layout > Breaks > Section Break: the current section ends after the selected paragraph
 * and a new section with the same settings begins; `type` is how the new section starts.
 */
export declare function insertSectionBreak(view: EditorView, model: DocumentModel, type: 'nextPage' | 'continuous' | 'evenPage' | 'oddPage'): DocumentModel;
/**
 * Marks paragraphs that end a section, like Word's formatting marks for section breaks, in the
 * editor's locale (read on each redraw, so a locale change shows once the view updates).
 */
export declare function sectionBreaksPlugin(locale: () => EditorLocale): Plugin<any>;
