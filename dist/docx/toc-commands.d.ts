import { type DocumentModel } from 'ooxml-core/docx';
import { type LayoutResult, type TextMeasurer } from 'ooxml-core/docx/layout';
import type { Transaction } from 'prosemirror-state';
import type { EditorView } from 'prosemirror-view';
/** Word page number text of the page where each top-level block starts, from Print Layout pagination. */
export declare function blockPageNumbers(model: DocumentModel, measurer?: TextMeasurer, layout?: LayoutResult): Map<string, string>;
/** Inserts a TOC before the block holding the caret, replacing it when it is an empty paragraph. */
export declare function insertTableOfContents(view: EditorView, model: DocumentModel, measurer?: TextMeasurer, levels?: number, captionLabel?: string): void;
/**
 * Rebuilds the document's TOC with current headings and page numbers (or, with `captionLabel`,
 * its table of figures from the current captions); false when there is none.
 */
export declare function updateTableOfContents(view: EditorView, model: DocumentModel, measurer?: TextMeasurer, captionLabel?: string): boolean;
/** Adds a TOC or table-of-figures refresh to an in-progress edit. */
export declare function refreshTableOfContents(tr: Transaction, model: DocumentModel, measurer?: TextMeasurer, captionLabel?: string): boolean;
/**
 * Removes the document's table of contents (Word's Remove Table of Contents). Text that shared a
 * paragraph with the field is kept. Returns false when there is no TOC to remove.
 */
export declare function removeTableOfContents(view: EditorView, model: DocumentModel, captionLabel?: string): boolean;
