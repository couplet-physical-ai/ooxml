import type { EditorView } from 'prosemirror-view';
export interface CoverPageText {
    title: string;
    subtitle: string;
    author: string;
    date: string;
}
/**
 * Insert > Cover Page: a plain centred title page at the top of the document (title, subtitle,
 * author, date) that pushes the existing content onto the next page. It is one simple design,
 * not Word's gallery of building blocks. `titleStyle` is the document's Title style id, if it has
 * one. Returns false for a read-only view.
 */
export declare function insertCoverPage(view: EditorView, text: CoverPageText, titleStyle?: string): boolean;
