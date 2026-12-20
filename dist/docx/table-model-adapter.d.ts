import type { Node as ProseMirrorNode } from 'prosemirror-model';
import type { DocumentModel, Paragraph, Table, TableStyleCatalog } from 'ooxml-core/docx';
export declare function tableNode(block: Table, paragraphNode: (paragraph: Paragraph) => ProseMirrorNode, tableStyles?: TableStyleCatalog, theme?: DocumentModel['theme'], nested?: boolean): ProseMirrorNode;
/** Older collaboration nodes omitted table properties. Current nodes can intentionally clear them. */
export declare function tablePropertiesFromNode(node: ProseMirrorNode, prior?: Table): Partial<Table>;
/** The block control around a table as the editor holds it. */
export declare const tableControl: (node: ProseMirrorNode, prior?: Table) => Pick<Table, 'contentControl'>;
/** Reads editable formatting from nodes rather than a stale prior model. */
export declare function tableFormattingFromNode(node: ProseMirrorNode): {
    rowProperties: Table['rowProperties'];
    cellMargins: Table['cellMargins'];
};
/** Rebuilds a simple (structurally editable) table directly from its visible ProseMirror rows. */
export declare function convertSimpleTable(node: ProseMirrorNode, convertParagraph: (paragraph: ProseMirrorNode) => Paragraph, prior?: Table): Table['rows'];
/**
 * Patches paragraph content back into a merged/nested/complex table's prior structure by cell
 * identity, leaving row/cell layout, merges and descriptive properties exactly as they were.
 */
export declare function convertMergedTable(node: ProseMirrorNode, prior: Table, convertParagraph: (paragraph: ProseMirrorNode) => Paragraph): Table;
/**
 * A merged or nested table back to the model: rebuilt from the node when its cells, merges or
 * grid were edited, otherwise patched by cell identity so its structure stays as authored.
 */
export declare function convertStructuredTable(node: ProseMirrorNode, prior: Table, convertParagraph: (paragraph: ProseMirrorNode) => Paragraph): Table;
