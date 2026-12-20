import type { DocumentModel } from 'ooxml-core/docx';
import type { EditorView } from 'prosemirror-view';
export type HeadingLevel = 0 | 1 | 2 | 3;
/** The style id of Word's built-in "heading N" in this document, if it defines one. */
export declare function headingStyleId(model: DocumentModel, level: 1 | 2 | 3): string | undefined;
/**
 * References > Add Text: makes the selected paragraphs level 1-3 headings (so the table of
 * contents collects them), or with level 0 returns them to the default paragraph style. Returns
 * false when the document has no such heading style or the view is read-only.
 */
export declare function setHeadingLevel(view: EditorView, model: DocumentModel, level: HeadingLevel): boolean;
