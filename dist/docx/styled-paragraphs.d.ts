import type { Node as ProseMirrorNode } from 'prosemirror-model';
import { type DocumentModel, type TableStyleConditionalFormatting } from 'ooxml-core/docx';
/** The nearest table cell's formatting at a paragraph boundary or a text cursor. */
export declare function tableStyleAt(doc: ProseMirrorNode, pos: number, model: DocumentModel | undefined): TableStyleConditionalFormatting | undefined;
/**
 * Walks visible ProseMirror paragraphs with their current table cell formatting and node position;
 * only those of top-level blocks `from` to `to` (exclusive) when given.
 */
export declare function visitStyledParagraphs(doc: ProseMirrorNode, model: DocumentModel, visit: (node: ProseMirrorNode, pos: number, tableStyle?: TableStyleConditionalFormatting) => void, from?: number, to?: number): void;
